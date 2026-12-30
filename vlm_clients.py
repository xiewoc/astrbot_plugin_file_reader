"""VLM OCR clients: OpenAI-compatible vLLM endpoints and AstrBot providers.

Both clients consume already-rendered JPEG page images from the PDF worker.
"""

from __future__ import annotations

import asyncio
import json
import math
import socket
from concurrent.futures import ThreadPoolExecutor
from urllib import error, parse, request

from .document_errors import OcrError

DEFAULT_VLM_MODEL = "PaddleOCR-VL-1.8"
DEFAULT_VLM_PROMPT = "OCR:"
DEFAULT_VLM_TIMEOUT_SECONDS = 300.0
MAX_VLM_RESPONSE_BYTES = 16 * 1024 * 1024


def _data_urls(images: list[str]) -> list[str]:
    if not isinstance(images, list) or not images or not all(isinstance(image, str) and image for image in images):
        raise OcrError("render_error", "没有可提交给 VLM 的页面图片")
    return [f"data:image/jpeg;base64,{image}" for image in images]


def _chat_url(base: str) -> str:
    base = base.strip().rstrip("/")
    parsed = parse.urlsplit(base)
    if parsed.scheme not in {"http", "https"} or not parsed.netloc:
        raise ValueError("VLM API 地址必须是 http(s) URL")
    return base if base.endswith("/chat/completions") else base + "/chat/completions"


class OpenAIVisionVLMClient:
    """Call an OpenAI-compatible vision endpoint such as vLLM PaddleOCR-VL."""

    def __init__(self, api_base: str = "http://127.0.0.1:8000/v1", *, model: str = DEFAULT_VLM_MODEL,
                 api_key: str = "", prompt: str = DEFAULT_VLM_PROMPT, timeout_seconds: float = DEFAULT_VLM_TIMEOUT_SECONDS,
                 max_tokens: int = 2048, dpi: int = 144, concurrency: int = 2) -> None:
        if not isinstance(model, str) or not model.strip():
            raise ValueError("VLM model name must not be empty")
        if not isinstance(timeout_seconds, (int, float)) or isinstance(timeout_seconds, bool) or not math.isfinite(timeout_seconds) or timeout_seconds <= 0:
            raise ValueError("VLM timeout must be a positive finite number")
        for name, value, low, high in (("max_tokens", max_tokens, 32, 8192), ("dpi", dpi, 48, 240), ("concurrency", concurrency, 1, 8)):
            if isinstance(value, bool) or not isinstance(value, int) or not low <= value <= high:
                raise ValueError(f"VLM {name} must be an integer in [{low}, {high}]")
        self.endpoint = _chat_url(api_base)
        self.model = model.strip()
        self._api_key = api_key.strip() if isinstance(api_key, str) and api_key.strip() else None
        self.prompt = prompt or DEFAULT_VLM_PROMPT
        self.timeout_seconds = float(timeout_seconds)
        self.max_tokens = max_tokens
        self.dpi = dpi
        self.concurrency = concurrency
        self.engine_label = f"{self.model} VLM (OpenAI-compatible API)"

    def _ocr_page(self, data_url: str, page_index: int) -> str:
        payload = {
            "model": self.model,
            "messages": [{"role": "user", "content": [
                {"type": "image_url", "image_url": {"url": data_url}},
                {"type": "text", "text": self.prompt},
            ]}],
            "temperature": 0.0, "max_tokens": self.max_tokens, "stream": False,
        }
        headers = {"Content-Type": "application/json", "Accept": "application/json"}
        if self._api_key:
            headers["Authorization"] = f"Bearer {self._api_key}"
        http_request = request.Request(self.endpoint, data=json.dumps(payload, separators=(",", ":")).encode("utf-8"), headers=headers, method="POST")
        try:
            with request.urlopen(http_request, timeout=self.timeout_seconds) as response:
                raw = response.read(MAX_VLM_RESPONSE_BYTES + 1)
        except error.HTTPError as exc:
            code = exc.code
            exc.close()
            raise OcrError("http", f"VLM API 返回 HTTP {code}（第 {page_index} 页）") from exc
        except error.URLError as exc:
            if isinstance(exc.reason, (TimeoutError, socket.timeout)):
                raise OcrError("timeout", f"VLM API 请求超时（第 {page_index} 页）") from exc
            raise OcrError("unavailable", "VLM API 服务不可用") from exc
        except (TimeoutError, socket.timeout) as exc:
            raise OcrError("timeout", f"VLM API 请求超时（第 {page_index} 页）") from exc
        except OSError as exc:
            raise OcrError("unavailable", "VLM API 服务通信失败") from exc
        if len(raw) > MAX_VLM_RESPONSE_BYTES:
            raise OcrError("oversized", "VLM API 响应超过大小限制")
        try:
            message = json.loads(raw.decode("utf-8"))["choices"][0]["message"]
            content = message.get("content", "")
            if isinstance(content, list):
                content = "".join(str(part.get("text", "")) for part in content if isinstance(part, dict))
        except (UnicodeDecodeError, json.JSONDecodeError, KeyError, IndexError, TypeError, AttributeError) as exc:
            raise OcrError("invalid_response", f"VLM API 响应无效（第 {page_index} 页）") from exc
        if not isinstance(content, str):
            raise OcrError("invalid_response", f"VLM API 文本无效（第 {page_index} 页）")
        return content.strip()

    def recognize_images(self, images: list[str]) -> list[str]:
        """OCR rendered pages, returning one stripped text entry per input image."""
        urls = _data_urls(images)
        if self.concurrency > 1 and len(urls) > 1:
            with ThreadPoolExecutor(max_workers=min(self.concurrency, len(urls)), thread_name_prefix="vlm-ocr") as pool:
                return list(pool.map(lambda item: self._ocr_page(item[1], item[0]), enumerate(urls, 1)))
        return [self._ocr_page(url, index) for index, url in enumerate(urls, 1)]


class AstrBotProviderOCRClient:
    """Use an AstrBot-configured vision-capable model provider for rendered pages."""

    def __init__(self, context, provider_id: str, *, prompt: str = DEFAULT_VLM_PROMPT,
                 timeout_seconds: float = DEFAULT_VLM_TIMEOUT_SECONDS, dpi: int = 144,
                 concurrency: int = 2) -> None:
        if not isinstance(provider_id, str):
            raise ValueError("AstrBot provider id must be a string")
        if not isinstance(timeout_seconds, (int, float)) or isinstance(timeout_seconds, bool) or not math.isfinite(timeout_seconds) or timeout_seconds <= 0:
            raise ValueError("Provider OCR timeout must be positive")
        if isinstance(dpi, bool) or not isinstance(dpi, int) or not 48 <= dpi <= 240:
            raise ValueError("VLM dpi must be an integer in [48, 240]")
        if isinstance(concurrency, bool) or not isinstance(concurrency, int) or not 1 <= concurrency <= 8:
            raise ValueError("VLM concurrency must be an integer in [1, 8]")
        self.context = context
        self.provider_id = provider_id
        self.prompt = prompt or DEFAULT_VLM_PROMPT
        self.timeout_seconds = float(timeout_seconds)
        self.dpi = dpi
        self.concurrency = concurrency
        self._loop: asyncio.AbstractEventLoop | None = None
        self.engine_label = f"AstrBot Provider VLM ({provider_id})"

    def bind_loop(self, loop: asyncio.AbstractEventLoop) -> None:
        self._loop = loop

    async def _recognize_async(self, urls: list[str]) -> list[str]:
        if self.context is None:
            raise OcrError("configuration", "未提供 AstrBot 上下文，无法使用所选模型供应商")
        semaphore = asyncio.Semaphore(self.concurrency)
        async def one(index: int, data_url: str) -> str:
            async with semaphore:
                try:
                    response = await asyncio.wait_for(
                        self.context.llm_generate(chat_provider_id=self.provider_id, prompt=self.prompt, image_urls=[data_url]),
                        timeout=self.timeout_seconds,
                    )
                except asyncio.TimeoutError as exc:
                    raise OcrError("timeout", f"供应商 VLM 请求超时（第 {index} 页）") from exc
                except OcrError:
                    raise
                except Exception as exc:
                    raise OcrError("provider", f"供应商 VLM OCR 失败（{type(exc).__name__}）") from exc
            text = getattr(response, "completion_text", "") if response is not None else ""
            return text.strip() if isinstance(text, str) else ""
        return list(await asyncio.gather(*(one(i, url) for i, url in enumerate(urls, 1))))

    def recognize_images(self, images: list[str]) -> list[str]:
        if self._loop is None:
            raise OcrError("configuration", "供应商 VLM 客户端尚未绑定事件循环")
        urls = _data_urls(images)
        future = asyncio.run_coroutine_threadsafe(self._recognize_async(urls), self._loop)
        waves = max(1, (len(urls) + self.concurrency - 1) // self.concurrency)
        try:
            return future.result(timeout=self.timeout_seconds * waves + 1.0)
        except OcrError:
            raise
        except TimeoutError as exc:
            future.cancel()
            raise OcrError("timeout", "AstrBot 供应商 VLM 总请求超时") from exc
