"""Document parsers executed only inside the disposable worker process.

This module intentionally has no AstrBot imports. Optional parser libraries are
imported lazily so a small worker only pays for the format it is asked to parse.
"""

from __future__ import annotations

import io
import warnings
from pathlib import Path
from typing import Optional, Union

from document_errors import (
    DependencyMissingError,
    FileReaderError,
    FileTooLargeError,
)


def _pdf_available() -> bool:
    try:
        import pdfminer.high_level  # noqa: F401
        import pdfminer.layout  # noqa: F401
    except ImportError:
        return False
    return True


def _docx_available() -> bool:
    try:
        import docx  # noqa: F401
        import docx2txt  # noqa: F401
    except ImportError:
        return False
    return True


def _pandas_available() -> bool:
    try:
        import pandas  # noqa: F401
    except ImportError:
        return False
    return True


def _pptx_available() -> bool:
    try:
        import pptx  # noqa: F401
    except ImportError:
        return False
    return True


def parse_text(file_path: Path, encoding: Optional[str] = None) -> str:
    """Read a text file, preferring an explicit or detected encoding."""
    try:
        import chardet
    except ImportError:
        chardet = None

    encodings_to_try = [] if chardet is not None else ["utf-8", "gbk", "gb2312", "latin1", "cp1252"]
    if encoding:
        encodings_to_try.insert(0, encoding)

    if chardet is not None:
        with open(file_path, "rb") as source:
            sample = source.read(10000)
            result = chardet.detect(sample)
        if result.get("confidence", 0) > 0.7 and result.get("encoding"):
            encodings_to_try.insert(0, result["encoding"])

    if "utf-8" not in encodings_to_try:
        encodings_to_try.append("utf-8")

    last_error = None
    for enc in encodings_to_try:
        try:
            with open(file_path, "r", encoding=enc) as source:
                return source.read()
        except (UnicodeDecodeError, LookupError) as exc:
            last_error = exc

    raise FileReaderError(
        f"无法解码文件 {file_path.name}，尝试的编码: {encodings_to_try}，最后错误: {last_error}"
    )


def parse_pdf_pages(file_path: Path, max_length: Optional[int] = None) -> tuple[str, list[str]]:
    """Extract the embedded text layer page by page, preserving blank-page positions."""
    if not _pdf_available():
        raise DependencyMissingError("需要安装 pdfminer.six 库")
    if file_path.stat().st_size > 10 * 1024 * 1024:
        raise FileTooLargeError("PDF 文件超过保守的 10 MB 安全限制")
    from pdfminer.high_level import extract_pages
    from pdfminer.layout import LTTextContainer
    limit = max_length if max_length else 40000
    pages: list[str] = []
    count = 0
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            for page_idx, page in enumerate(extract_pages(str(file_path), maxpages=60, caching=False)):
                page_parts: list[str] = []
                for element in page:
                    if not isinstance(element, LTTextContainer):
                        continue
                    room = limit + 1 - count
                    if room <= 0:
                        break
                    raw = element.get_text()
                    if not raw.strip():
                        continue
                    page_parts.append(raw[:room])
                    count += min(len(raw), room)
                page_text = "".join(page_parts).strip()
                pages.append(page_text)
                if count > limit or page_idx >= 59:
                    break
        content = "\n\n".join(text for text in pages if text).strip()
        return content, pages
    except MemoryError:
        raise
    except Exception as exc:
        raise FileReaderError(f"读取 PDF 失败（{type(exc).__name__}）") from exc


def parse_pdf(file_path: Path, max_length: Optional[int] = None) -> str:
    """Compatibility entry returning the combined embedded text layer."""
    return parse_pdf_pages(file_path, max_length=max_length)[0]


def parse_docx(file_path: Path) -> str:
    """Read a DOCX/DOC file, preserving the legacy conversion fallback for .doc."""
    if not _docx_available():
        raise DependencyMissingError("需要安装 docx2txt 和 python-docx 库")

    import docx2txt
    from docx import Document

    try:
        if file_path.suffix.lower() == ".doc":
            # Keep the legacy conversion fallback, but never leave a converted
            # copy on disk if this worker is killed for exceeding a limit.
            document = Document(str(file_path))
            converted = io.BytesIO()
            document.save(converted)
            converted.seek(0)
            return docx2txt.process(converted).strip()
        return docx2txt.process(str(file_path)).strip()
    except MemoryError:
        raise
    except Exception as exc:
        raise FileReaderError(f"读取Word文件失败: {exc}") from exc


def parse_excel(file_path: Path) -> str:
    """Parse every worksheet one at a time inside the worker."""
    if not _pandas_available():
        raise DependencyMissingError("需要安装 pandas 库")
    import pandas as pd

    try:
        results = []
        parsed_sheets = 0
        with pd.ExcelFile(file_path) as excel_file:
            for sheet_name in excel_file.sheet_names:
                try:
                    frame = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)
                    parsed_sheets += 1
                    if frame.empty:
                        results.append(f"工作表: {sheet_name} (空)")
                        continue
                    text = frame.to_string(index=False, na_rep="NA")
                    results.append(f"工作表: {sheet_name}\n{text}")
                except MemoryError:
                    raise
                except Exception as exc:
                    results.append(f"工作表: {sheet_name} (读取失败: {type(exc).__name__})")
        if not parsed_sheets:
            raise FileReaderError("Excel 所有工作表均读取失败")
        return "\n\n" + "=" * 50 + "\n\n".join(results)
    except MemoryError:
        raise
    except FileReaderError:
        raise
    except Exception as exc:
        raise FileReaderError(f"读取Excel文件失败: {exc}") from exc


def parse_csv(file_path: Path) -> str:
    """Read a CSV/TSV file with the original delimiter and encoding fallbacks."""
    if not _pandas_available():
        raise DependencyMissingError("需要安装 pandas 库")
    import pandas as pd

    try:
        with open(file_path, "rb") as source:
            sample = source.read(10000).decode("utf-8", errors="ignore")
        if "\t" in sample:
            sep = "\t"
        elif ";" in sample:
            sep = ";"
        else:
            sep = ","
        try:
            frame = pd.read_csv(file_path, sep=sep, encoding="utf-8")
        except UnicodeDecodeError:
            try:
                frame = pd.read_csv(file_path, sep=sep, encoding="gbk")
            except UnicodeDecodeError:
                frame = pd.read_csv(file_path, sep=sep, encoding="latin1")
        return frame.to_string(index=False)
    except MemoryError:
        raise
    except Exception as exc:
        raise FileReaderError(f"读取CSV文件失败: {exc}") from exc


def parse_pptx(file_path: Path) -> str:
    """Extract text from slides inside the worker."""
    if not _pptx_available():
        raise DependencyMissingError("需要安装 python-pptx 库")
    from pptx import Presentation

    try:
        presentation = Presentation(str(file_path))
        slides_content = []
        for index, slide in enumerate(presentation.slides, 1):
            slide_texts = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text:
                    text = shape.text.strip()
                    if text:
                        slide_texts.append(text)
                elif hasattr(shape, "text_frame") and shape.text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        text = paragraph.text.strip()
                        if text:
                            slide_texts.append(text)
            if slide_texts:
                slides_content.append(f"幻灯片 {index}:\n" + "\n".join(slide_texts))
        return "\n\n" + "=" * 50 + "\n\n".join(slides_content)
    except MemoryError:
        raise
    except Exception as exc:
        raise FileReaderError(f"读取PPTX文件失败: {exc}") from exc


def render_pdf_pages(file_path: Path, *, dpi: int = 144, max_pages: int = 60, quality: int = 90, page_indices: Optional[list[int]] = None) -> list[str]:
    """Rasterize PDF pages to JPEG Base64 inside the disposable worker."""
    try:
        import base64
        import pypdfium2 as pdfium
    except ImportError as exc:
        raise DependencyMissingError("PDF 转图片需要安装 pypdfium2 和 Pillow") from exc
    if not 48 <= dpi <= 240 or max_pages < 1 or not 30 <= quality <= 100:
        raise FileReaderError("PDF 渲染参数超出安全范围")
    try:
        document = pdfium.PdfDocument(str(file_path))
        images: list[str] = []
        scale = dpi / 72.0
        try:
            page_count = len(document)
            indices = range(min(page_count, max_pages)) if page_indices is None else page_indices
            for index in indices:
                if isinstance(index, bool) or not isinstance(index, int) or not 0 <= index < min(page_count, max_pages):
                    raise FileReaderError("PDF 页面索引超出范围")
                page = document[index]
                bitmap = page.render(scale=scale)
                image = bitmap.to_pil().convert("RGB")
                buffer = io.BytesIO()
                image.save(buffer, format="JPEG", quality=quality, optimize=True)
                images.append(base64.b64encode(buffer.getvalue()).decode("ascii"))
                bitmap.close()
                page.close()
        finally:
            document.close()
        return images
    except MemoryError:
        raise
    except Exception as exc:
        raise FileReaderError(f"PDF 转页面图片失败（{type(exc).__name__}）") from exc


def parse_document(file_type: str, file_path: Union[str, Path], *, max_length: Optional[int] = None, encoding: Optional[str] = None) -> str:
    """Dispatch a validated format to its pure parser."""
    path = Path(file_path)
    handlers = {
        "pdf": lambda: parse_pdf(path, max_length=max_length),
        "docx": lambda: parse_docx(path),
        "excel": lambda: parse_excel(path),
        "csv": lambda: parse_csv(path),
        "pptx": lambda: parse_pptx(path),
        "text": lambda: parse_text(path, encoding=encoding),
    }
    handler = handlers.get(file_type)
    if handler is None:
        raise FileReaderError(f"没有找到处理 {file_type} 的处理器")
    return handler()