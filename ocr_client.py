"""Client for the official PaddleOCR-VL-1.8 self-hosted layout-parsing API."""

from __future__ import annotations

import base64
import http.client
import json
import math
import os
import socket
import time
from pathlib import Path
from urllib import error, parse, request

from .document_errors import OcrError
from .document_sandbox import WorkerResult

DEFAULT_OCR_ENDPOINT = "http://127.0.0.1:8080"
DEFAULT_OCR_TIMEOUT_SECONDS = 1800.0
DEFAULT_OCR_MAX_RESPONSE_BYTES = 32 * 1024 * 1024
_DISABLED_VALUES = {"0", "false", "no", "off", "disabled"}


class PaddleOCRVLClient:
    """Convert image-only PDFs through PaddleOCR 3.8 / PaddleOCR-VL-1.8.

    The model and PP-DocLayoutV4 pipeline stay in a separately deployed service.
    This client only sends the original PDF and receives bounded Markdown text.
    """

    MODEL_VERSION = "PaddleOCR-VL-1.8"

    def __init__(
        self,
        endpoint: str = DEFAULT_OCR_ENDPOINT,
        *,
        timeout_seconds: float = DEFAULT_OCR_TIMEOUT_SECONDS,
        api_key: str | None = None,
        max_response_bytes: int = DEFAULT_OCR_MAX_RESPONSE_BYTES,
    ) -> None:
        endpoint = endpoint.strip().rstrip("/")
        parsed = parse.urlsplit(endpoint)
        if parsed.scheme not in {"http", "https"} or not parsed.netloc:
            raise ValueError("PaddleOCR-VL endpoint must be an http(s) URL")
        if not isinstance(timeout_seconds, (int, float)) or isinstance(timeout_seconds, bool) or not math.isfinite(timeout_seconds) or timeout_seconds <= 0:
            raise ValueError("OCR timeout must be a positive finite number")
        if isinstance(max_response_bytes, bool) or not isinstance(max_response_bytes, int) or max_response_bytes <= 0:
            raise ValueError("max_response_bytes must be a positive integer")
        if not endpoint.endswith("/layout-parsing"):
            endpoint += "/layout-parsing"
        self.endpoint = endpoint
        self.engine_label = f"{self.MODEL_VERSION} OCR (Markdown)"
        self.timeout_seconds = float(timeout_seconds)
        self._api_key = api_key.strip() if isinstance(api_key, str) and api_key.strip() else None
        self.max_response_bytes = max_response_bytes

    @classmethod
    def from_env(cls) -> "PaddleOCRVLClient | _MisconfiguredOCRClient | None":
        """Read opt-out and endpoint settings; invalid values fail only at OCR time."""
        enabled = os.environ.get("PADDLEOCR_VL_ENABLED", "1").strip().lower()
        if enabled in _DISABLED_VALUES:
            return None
        endpoint = os.environ.get("PADDLEOCR_VL_URL", DEFAULT_OCR_ENDPOINT).strip() or DEFAULT_OCR_ENDPOINT
        raw_timeout = os.environ.get("PADDLEOCR_VL_TIMEOUT_SECONDS", str(DEFAULT_OCR_TIMEOUT_SECONDS)).strip()
        try:
            timeout = float(raw_timeout)
        except ValueError:
            timeout = DEFAULT_OCR_TIMEOUT_SECONDS
        try:
            return cls(endpoint, timeout_seconds=timeout, api_key=os.environ.get("PADDLEOCR_VL_API_KEY"))
        except ValueError as exc:
            return _MisconfiguredOCRClient(str(exc))

    def _recognize_all_pages(self, path: str | Path) -> list[str]:
        try:
            source = Path(path).read_bytes()
        except OSError as exc:
            raise OcrError("read_error", "OCR 读取 PDF 失败") from exc
        payload = {
            "file": base64.b64encode(source).decode("ascii"),
            "fileType": 0,
            # The LLM only needs text; skip visualization/image base64 payloads.
            "visualize": False,
            "returnMarkdownImages": False,
            "restructurePages": False,
        }
        headers = {"Content-Type": "application/json", "Accept": "application/json"}
        if self._api_key:
            headers["Authorization"] = f"Bearer {self._api_key}"
        http_request = request.Request(
            self.endpoint,
            data=json.dumps(payload, separators=(",", ":")).encode("utf-8"),
            headers=headers,
            method="POST",
        )
        started = time.monotonic()
        try:
            with request.urlopen(http_request, timeout=self.timeout_seconds) as response:
                raw = bytearray()
                while True:
                    if time.monotonic() - started > self.timeout_seconds:
                        raise OcrError("timeout", "PaddleOCR-VL OCR 请求超时")
                    chunk = response.read(64 * 1024)
                    if not chunk:
                        break
                    raw.extend(chunk)
                    if len(raw) > self.max_response_bytes:
                        raise OcrError("oversized", "PaddleOCR-VL OCR 响应超过大小限制")
        except OcrError:
            raise
        except error.HTTPError as exc:
            code = exc.code
            exc.close()
            raise OcrError("http", f"PaddleOCR-VL OCR 返回 HTTP {code}") from exc
        except error.URLError as exc:
            reason = exc.reason
            if isinstance(reason, (TimeoutError, socket.timeout)):
                raise OcrError("timeout", "PaddleOCR-VL OCR 请求超时") from exc
            raise OcrError("unavailable", "PaddleOCR-VL OCR 服务不可用") from exc
        except (TimeoutError, socket.timeout) as exc:
            raise OcrError("timeout", "PaddleOCR-VL OCR 请求超时") from exc
        except (OSError, http.client.HTTPException) as exc:
            raise OcrError("unavailable", "PaddleOCR-VL OCR 服务通信失败") from exc

        try:
            body = json.loads(bytes(raw).decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise OcrError("invalid_response", "PaddleOCR-VL OCR 返回了无效 JSON") from exc
        if not isinstance(body, dict) or not isinstance(body.get("result"), dict):
            raise OcrError("invalid_response", "PaddleOCR-VL OCR 响应缺少 result")
        pages = body["result"].get("layoutParsingResults")
        if not isinstance(pages, list) or not pages:
            raise OcrError("invalid_response", "PaddleOCR-VL OCR 响应缺少页面结果")
        texts: list[str] = []
        for page in pages:
            markdown = page.get("markdown") if isinstance(page, dict) else None
            text = markdown.get("text") if isinstance(markdown, dict) else None
            if not isinstance(text, str):
                raise OcrError("invalid_response", "PaddleOCR-VL OCR 页面缺少 Markdown 文本")
            texts.append(text.strip())
        return texts

    def recognize_pdf_pages(self, path: str | Path, *, page_indices: list[int] | None = None) -> dict[int, str]:
        all_texts = self._recognize_all_pages(path)
        if page_indices is None:
            return dict(enumerate(all_texts))
        indices = sorted(set(page_indices))
        if not indices or any(not isinstance(i, int) or isinstance(i, bool) or i < 0 for i in indices):
            raise OcrError("invalid_response", "Paddle OCR 页面索引无效")
        missing = [index for index in indices if index >= len(all_texts)]
        if missing:
            raise OcrError("incomplete", f"Paddle OCR 缺少第 {missing[0] + 1} 页结果")
        return {index: all_texts[index] for index in indices}

    def recognize_pdf(self, path: str | Path, *, max_length: int | None = None) -> WorkerResult:
        all_texts = self._recognize_all_pages(path)
        texts = [text for text in all_texts if text.strip()]
        if not texts:
            raise OcrError("empty", "PaddleOCR-VL OCR 未识别出文字")
        content = "\n\n".join(texts)
        total_length = len(content)
        if max_length and total_length > max_length:
            content = content[:max_length]
        return WorkerResult(content=content, total_length=total_length, pages=tuple(all_texts), engine_label=self.engine_label)


class _MisconfiguredOCRClient:
    """Delayed configuration error, so importing the plugin remains non-fatal."""

    def __init__(self, detail: str) -> None:
        self._detail = detail

    def recognize_pdf(self, path: str | Path, *, max_length: int | None = None):
        raise OcrError("configuration", "PaddleOCR 图片 PDF 配置无效，请检查 PADDLEOCR_VL_URL")

    def recognize_pdf_pages(self, path: str | Path, *, page_indices: list[int] | None = None):
        raise OcrError("configuration", "PaddleOCR 图片 PDF 配置无效，请检查 PADDLEOCR_VL_URL")
