"""Settings and factory for selectable VLM / Paddle OCR backends."""

from __future__ import annotations

import os
from dataclasses import dataclass
from typing import Any, Mapping

from .ocr_client import DEFAULT_OCR_ENDPOINT, DEFAULT_OCR_TIMEOUT_SECONDS, PaddleOCRVLClient
from .vlm_clients import AstrBotProviderOCRClient, DEFAULT_VLM_MODEL, DEFAULT_VLM_PROMPT, DEFAULT_VLM_TIMEOUT_SECONDS, OpenAIVisionVLMClient

VLM_ENGINE = "vlm"
PADDLE_ENGINE = "paddle"


def _as_bool(value: Any, default: bool) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    if isinstance(value, str):
        folded = value.strip().lower()
        if folded in {"1", "true", "yes", "on", "enabled"}:
            return True
        if folded in {"0", "false", "no", "off", "disabled", ""}:
            return False
    return default


def _as_int(value: Any, default: int) -> int:
    if isinstance(value, bool):
        return default
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _as_float(value: Any, default: float) -> float:
    if isinstance(value, bool):
        return default
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def _pick(data: Mapping[str, Any], key: str, env_name: str, default: Any) -> Any:
    if key in data and data[key] is not None:
        return data[key]
    env_value = os.environ.get(env_name)
    return default if env_value is None else env_value


@dataclass(frozen=True)
class OCRSettings:
    enabled: bool = True
    engine: str = VLM_ENGINE
    vlm_source: str = "api"
    vlm_api_base: str = "http://127.0.0.1:8000/v1"
    vlm_model: str = DEFAULT_VLM_MODEL
    vlm_api_key: str = ""
    vlm_provider_id: str = ""
    vlm_prompt: str = DEFAULT_VLM_PROMPT
    vlm_timeout_seconds: float = DEFAULT_VLM_TIMEOUT_SECONDS
    vlm_max_tokens: int = 2048
    vlm_dpi: int = 144
    vlm_concurrency: int = 2
    paddle_endpoint: str = DEFAULT_OCR_ENDPOINT
    paddle_api_key: str = ""
    paddle_timeout_seconds: float = DEFAULT_OCR_TIMEOUT_SECONDS

    @classmethod
    def from_mapping(cls, values: Mapping[str, Any] | None) -> "OCRSettings":
        data = values or {}
        engine = str(_pick(data, "ocr_engine", "OCR_ENGINE", VLM_ENGINE)).strip().lower()
        if engine in {"ocr", "paddleocr", "paddle_ocr"}:
            engine = PADDLE_ENGINE
        if engine not in {VLM_ENGINE, PADDLE_ENGINE}:
            raise ValueError("ocr_engine must be vlm or paddle")
        source = str(_pick(data, "vlm_source", "OCR_VLM_SOURCE", "api")).strip().lower()
        if source in {"custom", "openai", "vllm"}:
            source = "api"
        if source in {"astrbot", "astrbot_provider"}:
            source = "provider"
        if source not in {"api", "provider"}:
            raise ValueError("vlm_source must be api or provider")
        enabled_value = data.get("ocr_enabled") if "ocr_enabled" in data else os.environ.get("OCR_ENABLED", os.environ.get("PADDLEOCR_VL_ENABLED"))
        return cls(
            enabled=_as_bool(enabled_value, True),
            engine=engine,
            vlm_source=source,
            vlm_api_base=str(_pick(data, "vlm_api_base", "OCR_VLM_API_BASE", "http://127.0.0.1:8000/v1") or "http://127.0.0.1:8000/v1").strip(),
            vlm_model=str(_pick(data, "vlm_model", "OCR_VLM_MODEL", DEFAULT_VLM_MODEL) or DEFAULT_VLM_MODEL).strip(),
            vlm_api_key=str(_pick(data, "vlm_api_key", "OCR_VLM_API_KEY", "") or "").strip(),
            vlm_provider_id=str(_pick(data, "vlm_provider_id", "OCR_VLM_PROVIDER_ID", "") or "").strip(),
            vlm_prompt=str(_pick(data, "vlm_prompt", "OCR_VLM_PROMPT", DEFAULT_VLM_PROMPT) or DEFAULT_VLM_PROMPT),
            vlm_timeout_seconds=_as_float(_pick(data, "vlm_timeout_seconds", "OCR_VLM_TIMEOUT_SECONDS", DEFAULT_VLM_TIMEOUT_SECONDS), DEFAULT_VLM_TIMEOUT_SECONDS),
            vlm_max_tokens=_as_int(_pick(data, "vlm_max_tokens", "OCR_VLM_MAX_TOKENS", 2048), 2048),
            vlm_dpi=_as_int(_pick(data, "vlm_dpi", "OCR_VLM_DPI", 144), 144),
            vlm_concurrency=_as_int(_pick(data, "vlm_concurrency", "OCR_VLM_CONCURRENCY", 2), 2),
            paddle_endpoint=str(_pick(data, "paddle_endpoint", "OCR_PADDLE_ENDPOINT", os.environ.get("PADDLEOCR_VL_URL", DEFAULT_OCR_ENDPOINT)) or DEFAULT_OCR_ENDPOINT).strip(),
            paddle_api_key=str(_pick(data, "paddle_api_key", "OCR_PADDLE_API_KEY", os.environ.get("PADDLEOCR_VL_API_KEY", "")) or "").strip(),
            paddle_timeout_seconds=_as_float(_pick(data, "paddle_timeout_seconds", "OCR_PADDLE_TIMEOUT_SECONDS", os.environ.get("PADDLEOCR_VL_TIMEOUT_SECONDS", DEFAULT_OCR_TIMEOUT_SECONDS)), DEFAULT_OCR_TIMEOUT_SECONDS),
        )


def build_ocr_client(settings: OCRSettings, *, context=None):
    """Create the selected OCR backend, or None when OCR is disabled."""
    if not settings.enabled:
        return None
    if settings.engine == PADDLE_ENGINE:
        return PaddleOCRVLClient(
            settings.paddle_endpoint, timeout_seconds=settings.paddle_timeout_seconds,
            api_key=settings.paddle_api_key,
        )
    if settings.vlm_source == "provider":
        return AstrBotProviderOCRClient(
            context, settings.vlm_provider_id, prompt=settings.vlm_prompt,
            timeout_seconds=settings.vlm_timeout_seconds, dpi=settings.vlm_dpi,
            concurrency=settings.vlm_concurrency,
        )
    return OpenAIVisionVLMClient(
        settings.vlm_api_base, model=settings.vlm_model, api_key=settings.vlm_api_key,
        prompt=settings.vlm_prompt, timeout_seconds=settings.vlm_timeout_seconds,
        max_tokens=settings.vlm_max_tokens, dpi=settings.vlm_dpi,
        concurrency=settings.vlm_concurrency,
    )