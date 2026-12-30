"""Disposable worker: apply local limits, parse one request, emit one result.

The parent additionally supervises CPU, wall-clock time and committed memory.
On POSIX this process also sets hard CPU/address-space rlimits before importing
any parser library. Only a small JSON result is written to the original stdout;
all parser/library output is redirected to stderr (discarded by the parent).
"""

from __future__ import annotations

import json
import math
import os
import sys
from pathlib import Path

from importlib.util import find_spec

WORKER_DIR = Path(__file__).resolve().parent
if str(WORKER_DIR) not in sys.path:
    sys.path.insert(0, str(WORKER_DIR))

EXIT_MEMORY_LIMIT = 20
MAX_REQUEST_BYTES = 64 * 1024
HARD_OUTPUT_CHARS = 1_000_000


def _apply_posix_limits(cpu_limit: float, memory_limit: int) -> None:
    if os.name != "posix":
        return
    import resource

    # RLIMIT_CPU has one-second granularity. The parent polls sub-second CPU
    # usage; this is the kernel-enforced backstop for a wedged worker.
    cpu_seconds = max(1, math.ceil(cpu_limit))
    resource.setrlimit(resource.RLIMIT_CPU, (cpu_seconds, cpu_seconds + 1))
    resource.setrlimit(resource.RLIMIT_AS, (memory_limit, memory_limit))
    # A limit signal must not leave untrusted parser core dumps on disk.
    resource.setrlimit(resource.RLIMIT_CORE, (0, 0))


def _emit(fd: int, payload: dict) -> None:
    encoded = json.dumps(payload, ensure_ascii=True, separators=(",", ":")).encode("ascii")
    view = memoryview(encoded)
    while view:
        written = os.write(fd, view)
        view = view[written:]


def _required_modules(file_type: str) -> tuple[str, ...]:
    return {
        "pdf": ("pdfminer", "pypdfium2"),
        "docx": ("docx", "docx2txt"),
        "excel": ("pandas",),
        "csv": ("pandas",),
        "pptx": ("pptx",),
    }.get(file_type, ())


def main() -> int:
    result_fd = os.dup(1)
    # Route anything a parser or C extension prints to stderr. The parent opens
    # stderr as DEVNULL, so arbitrary document-controlled output cannot fill a
    # pipe or corrupt the JSON protocol.
    os.dup2(2, 1)
    try:
        raw_request = sys.stdin.buffer.read(MAX_REQUEST_BYTES + 1)
        if not raw_request or len(raw_request) > MAX_REQUEST_BYTES:
            _emit(result_fd, {"ok": False, "kind": "FileReaderError", "message": "文档解析请求无效"})
            return 0
        request = json.loads(raw_request.decode("utf-8"))
        cpu_limit = float(request["cpu_limit_seconds"])
        memory_limit = int(request["memory_limit_bytes"])
        max_length = request.get("max_length")
        file_type = str(request["file_type"])
        file_path = str(request["path"])
        encoding = request.get("encoding")
        _apply_posix_limits(cpu_limit, memory_limit)

        from document_errors import DependencyMissingError, FileReaderError

        try:
            page_texts = None
            images: list[str] = []
            recognition_pages: list[int] = []
            if file_type == "pdf":
                from document_parsers import parse_pdf_pages

                content, page_texts = parse_pdf_pages(Path(file_path), max_length=max_length)
                if request.get("render_blank_pages"):
                    blank_pages = [index for index, text in enumerate(page_texts) if not text.strip()]
                    if blank_pages:
                        from document_parsers import render_pdf_pages

                        images = render_pdf_pages(Path(file_path), dpi=int(request.get("dpi", 144)), page_indices=blank_pages)
                        if len(images) != len(blank_pages):
                            raise FileReaderError("PDF 渲染页面数量不一致")
                        recognition_pages = blank_pages
            else:
                from document_parsers import parse_document

                content = parse_document(file_type, file_path, max_length=max_length, encoding=encoding)
        except MemoryError:
            return EXIT_MEMORY_LIMIT
        except DependencyMissingError as exc:
            # The parent already checked availability before spawning. If the
            # modules exist but their import failed here, the constrained import
            # ran out of memory rather than a dependency being absent.
            try:
                modules_present = all(find_spec(name) is not None for name in _required_modules(file_type))
            except MemoryError:
                return EXIT_MEMORY_LIMIT
            if modules_present:
                return EXIT_MEMORY_LIMIT
            _emit(result_fd, {"ok": False, "kind": type(exc).__name__, "message": str(exc)})
            return 0
        except FileReaderError as exc:
            _emit(result_fd, {"ok": False, "kind": type(exc).__name__, "message": str(exc)})
            return 0
        except Exception as exc:
            _emit(result_fd, {"ok": False, "kind": "FileReaderError", "message": f"读取文件失败（{type(exc).__name__}）"})
            return 0

        total_length = len(content)
        output_limit = max_length if max_length else HARD_OUTPUT_CHARS
        output_limit = max(1, int(output_limit))
        clipped = content[:output_limit]
        payload = {"ok": True, "content": clipped, "total_length": total_length}
        if page_texts is not None:
            payload["pages"] = page_texts
        if recognition_pages:
            payload["recognition_pages"] = recognition_pages
            payload["recognition_images"] = images
        _emit(result_fd, payload)
        return 0
    except MemoryError:
        return EXIT_MEMORY_LIMIT
    except Exception as exc:
        # Never include request paths or exception text from untrusted files.
        try:
            _emit(result_fd, {"ok": False, "kind": "FileReaderError", "message": f"文档解析进程失败（{type(exc).__name__}）"})
        except Exception:
            pass
        return 0
    finally:
        os.close(result_fd)


if __name__ == "__main__":
    raise SystemExit(main())
