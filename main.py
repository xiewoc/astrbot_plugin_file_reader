"""AstrBot adapter for the framework-independent document reader core."""

from astrbot.api.event import filter, AstrMessageEvent          # pyright: ignore[reportMissingImports]
from astrbot.api.star import Context, Star, register            # pyright: ignore[reportMissingImports]
from astrbot.api.provider import ProviderRequest                # pyright: ignore[reportMissingImports]
import astrbot.api.message_components as Comp                   # pyright: ignore[reportMissingImports]
from astrbot.api.all import *                                   # pyright: ignore[reportMissingImports]  # noqa: F403
from astrbot.api import logger                                  # pyright: ignore[reportMissingImports]

import asyncio
import hashlib
import time
from collections import OrderedDict
from datetime import datetime as dt
from pathlib import Path
from typing import Dict

from astrbot.core.agent.message import TextPart
from .file_reader_tools import build_file_reader_tools
from .document_errors import (
    DependencyMissingError, FileReaderError, FileTooLargeError, OcrError, ResourceLimitError,
    UnsupportedFileError,
)
# Re-exported for callers/tests that historically imported reader symbols from main.
from .document_reader import (
    CHARDET_AVAILABLE, DOCX2TXT_AVAILABLE, FILE_TYPES_CONFIG, PANDAS_AVAILABLE,
    PDFMINER_AVAILABLE, PYTHON_DOCX_AVAILABLE, PYTHON_PPTX_AVAILABLE, FileCategory,
    FileReader, FileTypeInfo, read_any_file_to_text,
)
from .ocr_client import PaddleOCRVLClient
from .ocr_config import OCRSettings, build_ocr_client
from .vlm_clients import AstrBotProviderOCRClient, OpenAIVisionVLMClient
from .session_cache import SessionFileCache, build_file_context, make_scope, mentions_file, quote_filename

__all__ = [
    "CHARDET_AVAILABLE", "DOCX2TXT_AVAILABLE", "FILE_TYPES_CONFIG", "PANDAS_AVAILABLE",
    "PDFMINER_AVAILABLE", "PYTHON_DOCX_AVAILABLE", "PYTHON_PPTX_AVAILABLE", "FileCategory",
    "FileReader", "FileTypeInfo", "OCRSettings", "OcrError", "OpenAIVisionVLMClient",
    "PaddleOCRVLClient", "read_any_file_to_text",
]


_MAX_SCOPE_PARSE_COUNTS = 1024


def _consume_future_exception(future: asyncio.Future) -> None:
    """Retrieve waiter-shared failures so owner-only failures are not logged as warnings."""
    if not future.cancelled():
        future.exception()


@register("astrbot_plugin_file_reader", "xiewoc",
          "一个将文件内容传给llm的插件", "1.1.3",
          "https://github.com/xiewoc/astrbot_plugin_file_reader")
class astrbot_plugin_file_reader(Star):
    """Read files on upload, but invoke the LLM only for file-related questions."""

    def __init__(self, context: Context, config=None, *, max_concurrent_parses: int = 2):
        super().__init__(context)
        if isinstance(max_concurrent_parses, bool) or not isinstance(max_concurrent_parses, int) or max_concurrent_parses < 1:
            raise ValueError("max_concurrent_parses must be a positive integer")
        self.max_concurrent_parses = max_concurrent_parses
        self.config = config
        self.file_reader = FileReader(max_file_size=20 * 1024 * 1024)
        if config is not None:
            settings = OCRSettings.from_mapping(config)
            self.file_reader.ocr_client = build_ocr_client(settings, context=context)
        self.cache = SessionFileCache()
        # Bound process fan-out; multiple chats share these parsing slots, while
        # downloads and hashing can still proceed independently.
        self._reader_semaphore = asyncio.Semaphore(self.max_concurrent_parses)
        self._inflight_parses: dict[tuple[str, str], asyncio.Future] = {}
        self._sweeper = None
        self.reading_history = []
        # Tool-visible success counts are scoped; retained recent history stays capped.
        self._scope_parse_counts: OrderedDict[str, int] = OrderedDict()
        if context is not None and hasattr(context, "add_llm_tools"):
            context.add_llm_tools(*build_file_reader_tools(self))

    async def _sweep_periodically(self):
        while True:
            await asyncio.sleep(60)
            self.cache.sweep()

    def _hash_local_file(self, path: str) -> str:
        """Hash AstrBot's downloaded copy in bounded chunks without modifying it."""
        digest = hashlib.sha256()
        with open(path, "rb") as source:
            for chunk in iter(lambda: source.read(1024 * 1024), b""):
                digest.update(chunk)
        return digest.hexdigest()

    def _parse_local_file(self, path: str) -> tuple[str, bool]:
        """Parse one already-downloaded attachment in the resource-limited worker."""
        content = self.file_reader.read_file(path, max_length=40000)
        truncated = "[内容截断" in content or len(content) > 40000
        return content[:40000], truncated

    def _read_local_file(self, path: str) -> tuple[str, str, bool]:
        """Compatibility helper for callers that need hash and text together."""
        digest = self._hash_local_file(path)
        content, truncated = self._parse_local_file(path)
        return digest, content, truncated

    @staticmethod
    def _attachment_name(item: Comp.File, path: str) -> str:
        return Path(str(getattr(item, "name", "") or path).replace("\\", "/")).name

    async def _process_file(self, item: Comp.File, scope: str, received_at: float) -> bool:
        label = hashlib.sha256(scope.encode()).hexdigest()[:10]
        ocr_client = getattr(self.file_reader, "ocr_client", None)
        if isinstance(ocr_client, AstrBotProviderOCRClient):
            ocr_client.bind_loop(asyncio.get_running_loop())
        try:
            path = await asyncio.wait_for(item.get_file(), timeout=20)
            if not path:
                raise FileNotFoundError("附件尚未下载")
            if Path(path).stat().st_size > self.file_reader.max_file_size:
                raise FileTooLargeError("附件超过 20 MB 的读取上限")
            name = self._attachment_name(item, path)
            # Hash before acquiring a parse slot. Repeated uploads of an already
            # cached attachment then need neither a worker process nor reparsing.
            digest = await asyncio.to_thread(self._hash_local_file, path)
            if self.cache.refresh_existing(
                scope, digest=digest, filename=name, received_at=received_at,
            ):
                logger.info(f"[file_reader] cache hit scope={label}")
                return False

            key = (scope, digest)
            inflight = self._inflight_parses.get(key)
            if inflight is not None:
                # Coalesce identical concurrent uploads. The owner performs the
                # one parse and cache admission; waiters do not hold a slot.
                await asyncio.shield(inflight)
                # Preserve alternate attachment names and refresh the TTL once
                # the owner has admitted the shared text to the cache.
                self.cache.refresh_existing(
                    scope, digest=digest, filename=name, received_at=received_at,
                )
                logger.info(f"[file_reader] coalesced scope={label}")
                return False

            owner = asyncio.get_running_loop().create_future()
            self._inflight_parses[key] = owner
            owner.add_done_callback(_consume_future_exception)
            try:
                async with self._reader_semaphore:
                    # Another task may have populated the cache while this one
                    # was queued for a concurrency slot.
                    if self.cache.refresh_existing(
                        scope, digest=digest, filename=name, received_at=received_at,
                    ):
                        owner.set_result(None)
                        logger.info(f"[file_reader] cache hit scope={label}")
                        return False
                    content, truncated = await asyncio.to_thread(
                        self._parse_local_file, path
                    )
            except BaseException as exc:
                if not owner.done():
                    if isinstance(exc, Exception):
                        owner.set_exception(exc)
                    else:
                        owner.set_exception(RuntimeError("解析任务已取消"))
                raise
            else:
                if not owner.done():
                    owner.set_result((content, truncated))
            finally:
                if self._inflight_parses.get(key) is owner:
                    del self._inflight_parses[key]

            if not content.strip():
                logger.warning("文件无可读取的文字，可能是扫描版 PDF")
                return False
            added = self.cache.add(
                scope, filename=name, digest=digest,
                text=content, truncated=truncated, received_at=received_at,
            )
            if added:
                self.reading_history.append({
                    "filename": name,
                    "timestamp": dt.now().isoformat(),
                    "success": True,
                })
                self.reading_history = self.reading_history[-50:]
                self.record_successful_parse(scope)
            logger.info(
                f"[file_reader] parsed scope={label} size_chars={len(content)} "
                f"stored={added} truncated={truncated}"
            )
            return added
        except TimeoutError:
            logger.warning(f"[file_reader] download timeout scope={label} limit=20s")
        except ResourceLimitError as exc:
            # Diagnostics identify only the exhausted budget, never the
            # attachment's name, path, or contents.
            logger.warning(
                f"[file_reader] resource limit scope={label} resource={exc.resource}"
            )
        except OcrError as exc:
            # OCR reasons are fixed codes; endpoint credentials and document
            # contents are never logged.
            logger.warning(f"[file_reader] ocr failed scope={label} reason={exc.reason}")
        except (FileNotFoundError, FileTooLargeError, UnsupportedFileError,
                DependencyMissingError, FileReaderError) as exc:
            # Do not log untrusted paths, original file content or access tokens.
            logger.warning(f"[file_reader] failed scope={label} cause={type(exc).__name__}")
        except Exception:
            logger.error(f"[file_reader] unexpected failure scope={label}")
        return False

    @filter.event_message_type(filter.EventMessageType.ALL)
    async def on_receive_msg(self, event: AstrMessageEvent, *_args, **_kwargs):
        """File attachments need not carry an @ mention or wake command.

        AstrBot's pipeline may pass additional positional context (issue #3).
        Accept and ignore it so the event handler remains compatible across
        framework 4.x releases.
        """
        scope = make_scope(event)
        received_at = time.monotonic()
        if self._sweeper is None or self._sweeper.done():
            self._sweeper = asyncio.create_task(self._sweep_periodically())
        files = [item for item in event.get_messages() if isinstance(item, Comp.File)]
        if files:
            label = hashlib.sha256(scope.encode()).hexdigest()[:10]
            logger.info(f"[file_reader] attachment event scope={label} count={len(files)}")
        if len(files) == 1:
            await self._process_file(files[0], scope, received_at)
        elif files:
            # Multiple attachments in one message may use the bounded pool in
            # parallel. Tiny arrival offsets preserve upload order in the cache
            # even when a later file finishes parsing first.
            await asyncio.gather(*(
                self._process_file(
                    item, scope, received_at + index * 1e-6
                )
                for index, item in enumerate(files)
            ))
        # Do not auto-reply: duplicate acknowledgments in multi-bot groups
        # are more disruptive than a silent upload. /readfiles lists uploads.

    @filter.command("readfiles")
    async def list_files(self, event: AstrMessageEvent):
        """Show files visible to the current group or private conversation."""
        files = self.cache.list(make_scope(event))
        if not files:
            yield event.plain_result("当前会话没有已读取文件。请先发送附件；若已发送，请检查 AstrBot 日志中的 [file_reader] 记录。")
            return
        names = "\n".join(f"• {quote_filename(doc.filename)}" for doc in files)
        yield event.plain_result(f"当前会话的文件：\n{names}")

    @filter.on_llm_request()
    async def on_request(self, event: AstrMessageEvent, req: ProviderRequest):
        """Only include text from a file in the requesting chat's scope."""
        scope = make_scope(event)
        files = self.cache.list(scope)
        filenames = [name for file in files for name in file.filenames]
        if not mentions_file(req.prompt or "", filenames):
            return
        if not files:
            logger.info("[file_reader] referenced file but cache is empty")
            return
        selected, ambiguous = self.cache.choose(scope, req.prompt or "")
        if ambiguous:
            options = "、".join(quote_filename(doc.filename) for doc in files)
            context = (
                f"当前会话未能唯一匹配所请求的文件。可用文件：{options}。"
                "请先询问用户要分析哪一份；如果用户指定的文件不在列表中，请提示重新上传。"
            )
        elif selected:
            context = build_file_context(selected)
        else:
            return
        req.extra_user_content_parts.append(TextPart(text=context).mark_as_temp())
        logger.info(f"[file_reader] request matched files={len(selected) if not ambiguous else 0} ambiguous={ambiguous}")

    def record_successful_parse(self, scope: str) -> None:
        counts = self._scope_parse_counts
        if scope not in counts and len(counts) >= _MAX_SCOPE_PARSE_COUNTS:
            counts.popitem(last=False)
        counts[scope] = counts.get(scope, 0) + 1
        counts.move_to_end(scope)

    def successful_parse_count(self, scope: str) -> int:
        counts = self._scope_parse_counts
        if scope not in counts:
            return 0
        counts.move_to_end(scope)
        return counts[scope]

    def get_stats(self) -> Dict:
        return {
            "total_read": len(self.reading_history),
            "success_read": sum(1 for h in self.reading_history if h.get("success")),
            "recent_files": self.reading_history[-10:],
        }

    async def terminate(self):
        if self._sweeper is not None:
            self._sweeper.cancel()
            try:
                await self._sweeper
            except asyncio.CancelledError:
                pass
        self.cache.clear()
        self._scope_parse_counts.clear()