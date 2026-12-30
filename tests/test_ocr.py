"""PaddleOCR-VL-1.8 fallback tests against a local protocol-compatible HTTP stub."""

from __future__ import annotations

import asyncio
import base64
import json
import os
import tempfile
import threading
import time
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from unittest.mock import patch

from test_document_formats import _create_pdf
from test_plugin_hooks import FakeEvent, FileSegment, _load_plugin

WORKSPACE = Path(__file__).resolve().parents[1]


class _StubHandler(BaseHTTPRequestHandler):
    def do_POST(self):  # noqa: N802 - BaseHTTPRequestHandler API
        length = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(length)
        try:
            body = json.loads(raw.decode("utf-8"))
        except Exception:
            body = None
        server = self.server
        server.requests.append({
            "path": self.path,
            "authorization": self.headers.get("Authorization"),
            "content_type": self.headers.get("Content-Type"),
            "body": body,
        })
        if server.delay_seconds:
            time.sleep(server.delay_seconds)
        try:
            if server.mode == "disconnect":
                self.close_connection = True
                return
            if server.mode == "http_error":
                self.send_response(503)
                self.end_headers()
                return
            if server.mode == "invalid_json":
                payload = b"{not-json"
            elif server.mode == "missing_markdown":
                payload = json.dumps({"result": {"layoutParsingResults": [{"prunedResult": {}}]}}).encode()
            else:
                pages = [{"prunedResult": {"page_index": i}, "markdown": {"text": text, "images": None}} for i, text in enumerate(server.page_texts)]
                payload = json.dumps({"errorCode": 0, "logId": "stub", "result": {"layoutParsingResults": pages}}, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            pass

    def log_message(self, format, *args):  # noqa: A002
        pass


class _OCRStubServer(ThreadingHTTPServer):
    daemon_threads = True

    def __init__(self):
        super().__init__(("127.0.0.1", 0), _StubHandler)
        self.requests: list[dict] = []
        self.mode = "ok"
        self.page_texts = ["# OCR_PAGE_1", "第二页 OCR_PAGE_2"]
        self.delay_seconds = 0.0

    @property
    def base_url(self):
        return f"http://127.0.0.1:{self.server_address[1]}"


class OCRFallbackTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.main = _load_plugin()

    def setUp(self):
        (WORKSPACE / ".local").mkdir(exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(dir=WORKSPACE / ".local")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.scanned = self.root / "scanned.pdf"
        _create_pdf(self.scanned, None)
        self.text_pdf = self.root / "text.pdf"
        _create_pdf(self.text_pdf, "ORIGINAL_PDF_TEXT_MARKER")
        self.server = _OCRStubServer()
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.addCleanup(self._close_server)

    def _close_server(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=4)

    def _client(self, **kwargs):
        return self.main.PaddleOCRVLClient(self.server.base_url, **kwargs)

    def _reader(self, **kwargs):
        return self.main.FileReader(max_file_size=20 * 1024 * 1024, **kwargs)

    def test_scanned_pdf_is_converted_to_markdown_by_paddleocr_vl_1_8(self):
        reader = self._reader(ocr_client=self._client(api_key="test-token"))
        original = self.scanned.read_bytes()
        text = reader.read_file(self.scanned, max_length=40000)
        self.assertIn("# OCR_PAGE_1", text)
        self.assertIn("# OCR_PAGE_1", text)
        self.assertNotIn("OCR_PAGE_2", text)
        self.assertIn("PaddleOCR-VL-1.8 OCR (Markdown)", text)
        self.assertEqual(len(self.server.requests), 1)
        sent = self.server.requests[0]
        self.assertEqual(sent["path"], "/layout-parsing")
        self.assertEqual(sent["authorization"], "Bearer test-token")
        self.assertEqual(sent["content_type"], "application/json")
        self.assertEqual(sent["body"]["fileType"], 0)
        self.assertIs(sent["body"]["visualize"], False)
        self.assertIs(sent["body"]["returnMarkdownImages"], False)
        self.assertEqual(base64.b64decode(sent["body"]["file"]), original)
        self.assertEqual(self.scanned.read_bytes(), original)
        # Public direct PDF helper uses the same fallback.
        direct = reader.read_pdf_to_text(self.scanned, max_length=40000)
        self.assertIn("# OCR_PAGE_1", direct)
        self.assertNotIn("OCR_PAGE_2", direct)
        self.assertEqual(len(self.server.requests), 2)

    def test_pdf_with_embedded_text_never_calls_ocr_service(self):
        reader = self._reader(ocr_client=self._client())
        text = reader.read_file(self.text_pdf, max_length=40000)
        self.assertIn("ORIGINAL_PDF_TEXT_MARKER", text)
        self.assertNotIn("PaddleOCR-VL-1.8 OCR", text)
        self.assertEqual(self.server.requests, [])

    def test_ocr_markdown_honors_character_budget(self):
        self.server.page_texts = ["X" * 1000 + "END_OCR_MARKER"]
        reader = self._reader(ocr_client=self._client())
        text = reader.read_file(self.scanned, max_length=100)
        self.assertTrue(text.startswith("X" * 100))
        self.assertNotIn("END_OCR_MARKER", text)
        self.assertIn("内容截断", text)
        self.assertIn(f"总长度: {len(self.server.page_texts[0]):,}", text)
        direct = reader.read_pdf_to_text(self.scanned, max_length=100)
        self.assertEqual(len(direct), 100)

    def test_ocr_errors_have_safe_reasons(self):
        client = self._client(timeout_seconds=5)
        reader = self._reader(ocr_client=client)
        self.server.mode = "http_error"
        with self.assertRaises(self.main.OcrError) as caught:
            reader.read_file(self.scanned, max_length=40000)
        self.assertEqual(caught.exception.reason, "http")
        self.assertNotIn(self.server.base_url, str(caught.exception))
        self.server.mode = "invalid_json"
        with self.assertRaises(self.main.OcrError) as caught:
            reader.read_file(self.scanned, max_length=40000)
        self.assertEqual(caught.exception.reason, "invalid_response")
        self.server.mode = "missing_markdown"
        with self.assertRaises(self.main.OcrError) as caught:
            reader.read_file(self.scanned, max_length=40000)
        self.assertEqual(caught.exception.reason, "invalid_response")

    def test_unavailable_and_slow_ocr_services_are_classified(self):
        # EOF without an HTTP response is a deterministic transport failure.
        self.server.mode = "disconnect"
        reader = self._reader(ocr_client=self._client(timeout_seconds=2))
        started = time.monotonic()
        with self.assertRaises(self.main.OcrError) as caught:
            reader.read_file(self.scanned, max_length=40000)
        self.assertEqual(caught.exception.reason, "unavailable")
        self.assertLess(time.monotonic() - started, 5)
        # A closed loopback endpoint also stops quickly; Windows may report
        # its timeout classification instead of ECONNREFUSED.
        dead_url = self.server.base_url
        self._close_server()
        client_cls = type(self._client())
        reader = self._reader(ocr_client=client_cls(dead_url, timeout_seconds=0.5))
        started = time.monotonic()
        with self.assertRaises(self.main.OcrError) as caught:
            reader.read_file(self.scanned, max_length=40000)
        self.assertIn(caught.exception.reason, ("unavailable", "timeout"))
        self.assertLess(time.monotonic() - started, 5)
        # Restart for the slow-response case.
        self.server = _OCRStubServer()
        self.server.delay_seconds = 0.5
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        reader = self._reader(ocr_client=self._client(timeout_seconds=0.08))
        started = time.monotonic()
        with self.assertRaises(self.main.OcrError) as caught:
            reader.read_file(self.scanned, max_length=40000)
        self.assertEqual(caught.exception.reason, "timeout")
        self.assertLess(time.monotonic() - started, 3)

    def test_environment_selects_endpoint_and_can_disable_ocr(self):
        env = {"PADDLEOCR_VL_ENABLED": "1", "PADDLEOCR_VL_URL": self.server.base_url + "/", "PADDLEOCR_VL_API_KEY": "env-secret"}
        with patch.dict(os.environ, env, clear=False):
            reader = self._reader()
            self.assertEqual(reader.ocr_client.endpoint, self.server.base_url + "/layout-parsing")
            text = reader.read_file(self.scanned, max_length=40000)
            self.assertIn("OCR_PAGE_1", text)
            self.assertEqual(self.server.requests[-1]["authorization"], "Bearer env-secret")
        with patch.dict(os.environ, {"PADDLEOCR_VL_ENABLED": "0"}, clear=False):
            disabled = self._reader()
            self.assertIsNone(disabled.ocr_client)
            with self.assertRaises(self.main.FileReaderError):
                disabled.read_file(self.scanned, max_length=40000)
        with patch.dict(os.environ, {"PADDLEOCR_VL_ENABLED": "1", "PADDLEOCR_VL_URL": "ftp://invalid"}, clear=False):
            misconfigured = self._reader()
            with self.assertRaises(self.main.OcrError) as caught:
                misconfigured.read_file(self.scanned, max_length=40000)
            self.assertEqual(caught.exception.reason, "configuration")

    def test_plugin_upload_caches_ocr_markdown_and_fails_closed(self):
        env = {"PADDLEOCR_VL_ENABLED": "1", "PADDLEOCR_VL_URL": self.server.base_url}
        with patch.dict(os.environ, env, clear=False):
            plugin = self.main.astrbot_plugin_file_reader(context=None)
            event = FakeEvent("group-OCR", "u1", [FileSegment(str(self.scanned), "scan.pdf")])
            asyncio.run(plugin.on_receive_msg(event))
        docs = plugin.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-OCR")
        self.assertEqual(len(docs), 1)
        self.assertIn("OCR_PAGE_1", docs[0].text)
        self.assertEqual(len(plugin.reading_history), 1)
        # The same scan reuses cached OCR Markdown without another HTTP call.
        calls = len(self.server.requests)
        with patch.dict(os.environ, env, clear=False):
            again = FakeEvent("group-OCR", "u2", [FileSegment(str(self.scanned), "scan-renamed.pdf")])
            asyncio.run(plugin.on_receive_msg(again))
        self.assertEqual(len(self.server.requests), calls)
        # A failed OCR conversion does not admit partial text to the cache.
        self.server.mode = "http_error"
        with patch.dict(os.environ, {"PADDLEOCR_VL_ENABLED": "1", "PADDLEOCR_VL_URL": self.server.base_url}, clear=False):
            failing = self.main.astrbot_plugin_file_reader(context=None)
            bad = FakeEvent("group-Fail", "u1", [FileSegment(str(self.scanned), "bad.pdf")])
            asyncio.run(failing.on_receive_msg(bad))
        self.assertEqual(failing.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-Fail"), [])
        self.assertEqual(failing.reading_history, [])


if __name__ == "__main__":
    unittest.main()
