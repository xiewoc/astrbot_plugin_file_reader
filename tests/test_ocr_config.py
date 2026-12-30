"""Configuration and VLM backend regressions for selectable OCR engines."""

from __future__ import annotations

import asyncio
import base64
import json
import os
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from test_document_formats import _create_pdf
from test_plugin_hooks import FakeEvent, FileSegment, _load_plugin

WORKSPACE = Path(__file__).resolve().parents[1]


def patch_env(values):
    return patch.dict(os.environ, values, clear=False)




def _create_pdf_multi(path: Path, texts: list[str | None]) -> None:
    """Create a valid multi-page PDF with text pages and image-like (q Q) blank pages."""
    count = len(texts)
    font_id = 3 + 2 * count
    kids = " ".join(f"{3 + 2 * i} 0 R" for i in range(count))
    objects: list[bytes] = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        f"<< /Type /Pages /Kids [{kids}] /Count {count} >>".encode(),
    ]
    for i, text in enumerate(texts):
        objects.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 {font_id} 0 R >> >> /Contents {4 + 2 * i} 0 R >>".encode())
        stream = f"BT /F1 12 Tf 50 700 Td ({text}) Tj ET".encode("ascii") if text else b"q Q"
        objects.append(b"<< /Length " + str(len(stream)).encode() + b" >>\nstream\n" + stream + b"\nendstream")
    objects.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    result = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj_id, obj in enumerate(objects, 1):
        offsets.append(len(result))
        result.extend(f"{obj_id} 0 obj\n".encode())
        result.extend(obj)
        result.extend(b"\nendobj\n")
    startxref = len(result)
    result.extend(f"xref\n0 {len(objects) + 1}\n".encode())
    result.extend(b"0000000000 65535 f \n")
    for offset in offsets[1:]:
        result.extend(f"{offset:010d} 00000 n \n".encode())
    result.extend(f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{startxref}\n%%EOF\n".encode())
    path.write_bytes(result)

class _VLMHandler(BaseHTTPRequestHandler):
    def do_POST(self):  # noqa: N802
        server = self.server
        raw = self.rfile.read(int(self.headers.get("Content-Length", "0")))
        body = json.loads(raw.decode("utf-8"))
        server.requests.append({"path": self.path, "auth": self.headers.get("Authorization"), "body": body})
        if server.mode == "error":
            self.send_response(503)
            self.end_headers()
            return
        blocks = body["messages"][0]["content"]
        image_url = next(block["image_url"]["url"] for block in blocks if block["type"] == "image_url")
        encoded_image = image_url.split(",", 1)[1]
        if encoded_image in server.marker_map:
            marker = server.marker_map[encoded_image]
        elif server.echo_marker:
            marker = base64.b64decode(encoded_image).decode("ascii")
        else:
            marker = "API_PAGE_MARKDOWN"
        payload = json.dumps({"choices": [{"message": {"role": "assistant", "content": f"# {marker}\n\nRecognized"}}]}).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)

    def log_message(self, fmt, *args):
        pass


class _VLMStub(ThreadingHTTPServer):
    def __init__(self):
        super().__init__(("127.0.0.1", 0), _VLMHandler)
        self.requests = []
        self.mode = "ok"
        self.echo_marker = False
        self.marker_map = {}

    @property
    def base_url(self):
        return f"http://127.0.0.1:{self.server_port}/v1"


class OCRConfigurationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.main = _load_plugin()

    def setUp(self):
        (WORKSPACE / ".local").mkdir(exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(dir=WORKSPACE / ".local")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.scanned = self.root / "scan.pdf"
        _create_pdf(self.scanned, None)
        self.server = _VLMStub()
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.addCleanup(self._close_server)

    def _close_server(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=3)

    def test_schema_options_and_defaults_are_available_to_astrbot(self):
        schema = json.loads((WORKSPACE / "_conf_schema.json").read_text(encoding="utf-8"))
        self.assertEqual(schema, json.loads((WORKSPACE / "config.schema.json").read_text(encoding="utf-8")))
        self.assertEqual(schema["ocr_engine"]["options"], ["vlm", "paddle"])
        self.assertEqual(schema["vlm_source"]["options"], ["api", "provider"])
        self.assertEqual(schema["vlm_provider_id"]["_special"], "select_provider")
        self.assertTrue(schema["vlm_api_key"]["secret"])
        self.assertNotIn("condition", schema["ocr_enabled"])
        self.assertEqual(schema["ocr_engine"]["condition"], {"ocr_enabled": True})
        self.assertEqual(schema["vlm_source"]["condition"], {"ocr_enabled": True, "ocr_engine": "vlm"})
        api_condition = {"ocr_enabled": True, "ocr_engine": "vlm", "vlm_source": "api"}
        for key in ("vlm_api_base", "vlm_model", "vlm_api_key", "vlm_max_tokens"):
            self.assertEqual(schema[key]["condition"], api_condition)
        self.assertEqual(schema["vlm_provider_id"]["condition"], {"ocr_enabled": True, "ocr_engine": "vlm", "vlm_source": "provider"})
        for key in ("vlm_prompt", "vlm_dpi", "vlm_concurrency", "vlm_timeout_seconds"):
            self.assertEqual(schema[key]["condition"], {"ocr_enabled": True, "ocr_engine": "vlm"})
        for key in ("paddle_endpoint", "paddle_api_key", "paddle_timeout_seconds"):
            self.assertEqual(schema[key]["condition"], {"ocr_enabled": True, "ocr_engine": "paddle"})
        defaults = {key: value["default"] for key, value in schema.items()}
        settings = self.main.OCRSettings.from_mapping(defaults)
        self.assertEqual(settings.engine, "vlm")
        self.assertEqual(settings.vlm_source, "api")
        self.assertEqual(settings.vlm_api_base, "http://127.0.0.1:8000/v1")
        self.assertEqual(settings.vlm_model, "PaddleOCR-VL-1.8")
        self.assertEqual(settings.paddle_endpoint, "http://127.0.0.1:8080")

    def test_engine_aliases_and_factory_selection(self):
        vlm = self.main.OCRSettings.from_mapping({"ocr_engine": "vlm", "vlm_api_base": self.server.base_url})
        client = self.main.build_ocr_client(vlm)
        self.assertIsInstance(client, self.main.OpenAIVisionVLMClient)
        self.assertEqual(client.endpoint, self.server.base_url + "/chat/completions")
        paddle = self.main.OCRSettings.from_mapping({"ocr_engine": "paddleocr", "paddle_endpoint": "http://127.0.0.1:9999"})
        self.assertEqual(paddle.engine, "paddle")
        self.assertIsInstance(self.main.build_ocr_client(paddle), self.main.PaddleOCRVLClient)
        disabled = self.main.OCRSettings.from_mapping({"ocr_enabled": False})
        self.assertIsNone(self.main.build_ocr_client(disabled))
        with self.assertRaises(ValueError):
            self.main.OCRSettings.from_mapping({"ocr_engine": "unknown"})
        with self.assertRaises(ValueError):
            self.main.OCRSettings.from_mapping({"vlm_source": "unknown"})

    def test_config_values_override_environment_and_missing_keys_fall_back(self):
        env = {"OCR_ENGINE": "paddle", "OCR_VLM_API_KEY": "from-env", "OCR_VLM_CONCURRENCY": "4", "OCR_PADDLE_ENDPOINT": "http://127.0.0.1:9999"}
        with patch_env(env):
            settings = self.main.OCRSettings.from_mapping({"ocr_engine": "vlm", "vlm_concurrency": 2})
            self.assertEqual(settings.engine, "vlm")
            self.assertEqual(settings.vlm_api_key, "from-env")
            self.assertEqual(settings.vlm_concurrency, 2)
            self.assertEqual(settings.paddle_endpoint, "http://127.0.0.1:9999")
    def test_single_worker_returns_blank_page_images_with_text_pages(self):
        mixed = self.root / "probe-mixed.pdf"
        _create_pdf_multi(mixed, ["", "EMBEDDED_PAGE_2", "", "EMBEDDED_PAGE_4", ""])
        reader = self.main.FileReader(max_file_size=20 * 1024 * 1024, ocr_client=False)
        result = reader._sandbox.parse(mixed, "pdf", max_length=40000, render_blank_pages=True, dpi=72)
        self.assertEqual(result.pages, ("", "EMBEDDED_PAGE_2", "", "EMBEDDED_PAGE_4", ""))
        self.assertEqual(result.recognition_pages, (0, 2, 4))
        self.assertEqual(len(result.recognition_images), 3)
        for image in result.recognition_images:
            self.assertEqual(base64.b64decode(image)[:2], b"\xff\xd8")

    def test_vlm_api_recognizes_images_concurrently_and_preserves_order(self):
        images = [base64.b64encode(b"PAGE_A").decode(), base64.b64encode(b"PAGE_B").decode()]
        self.server.echo_marker = True
        client = self.main.OpenAIVisionVLMClient(
            self.server.base_url + "/", model="PaddleOCR-VL-1.8", api_key="test-token",
            prompt="OCR:", max_tokens=777, dpi=100, concurrency=2,
        )
        texts = client.recognize_images(images)
        self.assertEqual(texts, ["# PAGE_A\n\nRecognized", "# PAGE_B\n\nRecognized"])
        self.assertEqual(len(self.server.requests), 2)
        for request in self.server.requests:
            self.assertEqual(request["path"], "/v1/chat/completions")
            self.assertEqual(request["auth"], "Bearer test-token")
            body = request["body"]
            self.assertEqual(body["model"], "PaddleOCR-VL-1.8")
            self.assertEqual(body["max_tokens"], 777)
            self.assertEqual(body["temperature"], 0.0)
            self.assertEqual(body["messages"][0]["content"][1], {"type": "text", "text": "OCR:"})

    def test_mixed_pdf_ocrs_only_blank_pages_and_merges_in_page_order(self):
        mixed = self.root / "mixed.pdf"
        _create_pdf_multi(mixed, ["", "EMBEDDED_PAGE_2", "", "EMBEDDED_PAGE_4", ""])
        reader = self.main.FileReader(ocr_client=False)
        probe = reader._sandbox.parse(mixed, "pdf", max_length=40000, render_blank_pages=True, dpi=144)
        self.assertEqual(len(probe.recognition_images), 3)
        reader.ocr_client = self.main.OpenAIVisionVLMClient(self.server.base_url, concurrency=1)
        output = reader.read_file(mixed, max_length=40000)
        self.assertEqual(len(self.server.requests), 3)
        self.assertEqual([request["body"]["messages"][0]["content"][1]["text"] for request in self.server.requests], ["OCR:"] * 3)
        body = output.split("\n\n" + "=" * 60)[0]
        ocr_positions = [index for index in range(len(body)) if body.startswith("Recognized", index)]
        self.assertEqual(len(ocr_positions), 3)
        self.assertEqual(ocr_positions[0] < body.index("EMBEDDED_PAGE_2") < ocr_positions[1] < body.index("EMBEDDED_PAGE_4") < ocr_positions[2], True)
        self.assertEqual(body.count("EMBEDDED_PAGE_2"), 1)
        self.assertIn("PaddleOCR-VL-1.8 VLM (OpenAI-compatible API)", output)
        # The direct helper uses the same one-worker hybrid merge.
        self.assertEqual(reader.read_pdf_to_text(mixed), output.split("\n\n" + "=" * 60)[0])

    def test_plugin_vlm_api_config_and_failure_handling(self):
        config = {"ocr_enabled": True, "ocr_engine": "vlm", "vlm_source": "api", "vlm_api_base": self.server.base_url, "vlm_concurrency": 1}
        plugin = self.main.astrbot_plugin_file_reader(context=None, config=config)
        event = FakeEvent("group-VLM", "u1", [FileSegment(str(self.scanned), "scan.pdf")])
        asyncio.run(plugin.on_receive_msg(event))
        docs = plugin.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-VLM")
        self.assertEqual(len(docs), 1)
        self.assertIn("API_PAGE_MARKDOWN", docs[0].text)
        self.assertEqual(len(self.server.requests), 1)
        self.server.mode = "error"
        with self.assertRaises(self.main.OcrError) as caught:
            self.main.OpenAIVisionVLMClient(self.server.base_url, concurrency=1).recognize_images(["ZmFrZQ=="])
        self.assertEqual(caught.exception.reason, "http")
        self.assertIsNone(self.main.FileReader(ocr_client=False).ocr_client)

    def test_astrbot_provider_backend_uses_selected_chat_provider(self):
        calls = []
        class Context:
            async def llm_generate(self, **kwargs):
                calls.append(kwargs)
                await asyncio.sleep(0.01)
                return SimpleNamespace(completion_text="# PROVIDER_PAGE_OCR")
        config = {"ocr_engine": "vlm", "vlm_source": "provider", "vlm_provider_id": "vision-ocr", "vlm_prompt": "OCR:", "vlm_concurrency": 1}
        plugin = self.main.astrbot_plugin_file_reader(context=Context(), config=config)
        event = FakeEvent("group-Prov", "u1", [FileSegment(str(self.scanned), "scan.pdf")])
        asyncio.run(plugin.on_receive_msg(event))
        docs = plugin.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-Prov")
        self.assertEqual(len(docs), 1)
        self.assertIn("PROVIDER_PAGE_OCR", docs[0].text)
        self.assertIn("AstrBot Provider VLM (vision-ocr)", docs[0].text)
        self.assertEqual(plugin.file_reader.ocr_client.concurrency, 1)
        self.assertEqual(len(calls), 1)
        self.assertEqual(calls[0]["chat_provider_id"], "vision-ocr")
        self.assertEqual(calls[0]["prompt"], "OCR:")
        self.assertTrue(calls[0]["image_urls"][0].startswith("data:image/jpeg;base64,"))
        raw = base64.b64decode(calls[0]["image_urls"][0].split(",", 1)[1])
        self.assertEqual(raw[:2], b"\xff\xd8")

    def test_missing_provider_selection_is_reported_not_silently_ignored(self):
        plugin = self.main.astrbot_plugin_file_reader(context=None, config={"ocr_engine": "vlm", "vlm_source": "provider"})
        event = FakeEvent("group-Miss", "u1", [FileSegment(str(self.scanned), "scan.pdf")])
        asyncio.run(plugin.on_receive_msg(event))
        self.assertEqual(plugin.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-Miss"), [])
        self.assertIsInstance(plugin.file_reader.ocr_client, self.main.AstrBotProviderOCRClient)
