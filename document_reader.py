"""Framework-independent document reader: validation, detection and worker dispatch.

AstrBot integration lives in main.py. Keeping this core free of framework and
heavy parser imports makes startup cheap and allows direct unit testing.
"""

from __future__ import annotations

from dataclasses import dataclass
from enum import Enum
from functools import lru_cache
from importlib.util import find_spec
from pathlib import Path
from typing import Dict, Optional, Set, Tuple, Union
from zipfile import BadZipFile, ZipFile
from datetime import datetime as dt

from .document_errors import (
    DependencyMissingError, FileReaderError, FileTooLargeError, OcrError,
    UnsupportedFileError,
)
from .ocr_client import PaddleOCRVLClient
from .document_sandbox import (
    DEFAULT_CPU_LIMIT_SECONDS, DEFAULT_MEMORY_LIMIT_BYTES, DEFAULT_WALL_TIMEOUT_SECONDS,
    DocumentSandbox, WorkerResult,
)


def _module_installed(name: str) -> bool:
    """Check availability without importing a heavy parser into the bot process."""
    try:
        return find_spec(name) is not None
    except (ImportError, ValueError):
        return False


# 仅为依赖诊断探测安装情况；真正的解析库只在一次性 worker 中导入。
PDFMINER_AVAILABLE = _module_installed("pdfminer")
DOCX2TXT_AVAILABLE = _module_installed("docx2txt")
PANDAS_AVAILABLE = _module_installed("pandas")
PYTHON_DOCX_AVAILABLE = _module_installed("docx")
PYTHON_PPTX_AVAILABLE = _module_installed("pptx")
CHARDET_AVAILABLE = _module_installed("chardet")


# 常量定义
class FileCategory(Enum):
    DOCUMENT = "document"
    SPREADSHEET = "spreadsheet"
    PRESENTATION = "presentation"
    CODE = "code"
    MARKUP = "markup"
    CONFIG = "config"
    TEXT = "text"
    OTHER = "other"

@dataclass
class FileTypeInfo:
    """文件类型信息"""
    extensions: Set[str]
    category: FileCategory
    handler: str
    mime_types: Optional[Set[str]] = None
    requires: Optional[Set[str]] = None  # 需要的库
    max_size: Optional[int] = None  # 最大文件大小（字节）

# 文件类型配置
FILE_TYPES_CONFIG = {
    # 文档格式
    "pdf": FileTypeInfo(
        extensions={".pdf"},
        category=FileCategory.DOCUMENT,
        handler="read_pdf_to_text",
        mime_types={"application/pdf"},
        requires={"pdfminer"},
        max_size=10 * 1024 * 1024  # 资源隔离 worker 下保守的 PDF 输入上限
    ),
    "docx": FileTypeInfo(
        extensions={".docx", ".doc"},
        category=FileCategory.DOCUMENT,
        handler="read_docx_to_text",
        mime_types={
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "application/msword"
        },
        requires={"docx2txt", "python-docx"}
    ),
    
    # 电子表格
    "excel": FileTypeInfo(
        extensions={".xlsx", ".xls", ".xlsm", ".ods"},
        category=FileCategory.SPREADSHEET,
        handler="read_excel_to_text",
        mime_types={
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "application/vnd.ms-excel"
        },
        requires={"pandas"}
    ),
    "csv": FileTypeInfo(
        extensions={".csv"},
        category=FileCategory.SPREADSHEET,
        handler="read_csv_to_text",
        mime_types={"text/csv"},
        requires={"pandas"}
    ),
    
    # 演示文稿
    "pptx": FileTypeInfo(
        extensions={".pptx", ".ppt", ".odp"},
        category=FileCategory.PRESENTATION,
        handler="read_pptx_to_text",
        mime_types={
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            "application/vnd.ms-powerpoint"
        },
        requires={"python-pptx"}
    ),
    
    # 文本文件（包括代码、配置等）
    "text": FileTypeInfo(
        extensions={
            ".txt", ".log", ".md", ".markdown", ".json", ".xml", ".html", ".htm",
            ".yaml", ".yml", ".ini", ".cfg", ".conf", ".properties", ".env",
            ".py", ".java", ".cpp", ".c", ".h", ".hpp", ".cs", ".js", ".ts",
            ".php", ".rb", ".go", ".rs", ".swift", ".kt", ".scala", ".sh",
            ".bash", ".ps1", ".bat", ".cmd", ".vbs", ".sql", ".toml"
        },
        category=FileCategory.TEXT,
        handler="read_text_file",
        mime_types={"text/plain", "text/x-python", "application/json", "text/xml", "text/html"},
        max_size=20 * 1024 * 1024  # 与插件单文件大小上限保持一致
    ),
}

class FileReader:
    """文件读取器"""
    
    # 扩展名到文件类型的映射（自动生成）
    EXTENSION_TO_TYPE: Dict[str, str] = {}
    for file_type, info in FILE_TYPES_CONFIG.items():
        for ext in info.extensions:
            EXTENSION_TO_TYPE[ext.lower()] = file_type
    
    def __init__(
        self,
        max_file_size: Optional[int] = None,
        *,
        sandbox: Optional[DocumentSandbox] = None,
        cpu_limit_seconds: float = DEFAULT_CPU_LIMIT_SECONDS,
        wall_timeout_seconds: float = DEFAULT_WALL_TIMEOUT_SECONDS,
        memory_limit_bytes: int = DEFAULT_MEMORY_LIMIT_BYTES,
        ocr_client: PaddleOCRVLClient | bool | None = None,
    ):
        self.max_file_size = max_file_size or 50 * 1024 * 1024  # 默认50MB
        self._sandbox = sandbox or DocumentSandbox(
            cpu_limit_seconds=cpu_limit_seconds,
            wall_timeout_seconds=wall_timeout_seconds,
            memory_limit_bytes=memory_limit_bytes,
        )
        if ocr_client is False:
            self.ocr_client = None
        elif ocr_client is None:
            self.ocr_client = PaddleOCRVLClient.from_env()
        else:
            self.ocr_client = ocr_client

    def _parse_in_worker(
        self, file_type: str, file_path, max_length: Optional[int] = None, encoding: Optional[str] = None,
        *, render_blank_pages: bool = False, dpi: int = 144,
    ) -> WorkerResult:
        """Run parsing (and optional blank-page rasterization) in one isolated worker."""
        return self._sandbox.parse(
            file_path, file_type, max_length=max_length, encoding=encoding,
            render_blank_pages=render_blank_pages, dpi=dpi,
        )

    def cleanup_temp_files(self):
        """Compatibility no-op: conversion temp files now live inside the worker."""

    @lru_cache(maxsize=100)
    def detect_file_type(self, file_path: Union[str, Path]) -> Optional[str]:
        """
        检测文件类型
        
        优先级：
        1. 通过python-magic检测MIME类型
        2. 通过文件扩展名
        3. 通过文件内容分析（如果前两者失败）
        """
        file_path = Path(file_path)
        
        if not file_path.exists():
            raise FileNotFoundError(f"文件不存在: {file_path}")
            
        # 方法1：使用python-magic检测MIME类型
        try:
            import magic
            mime_type = magic.from_file(str(file_path), mime=True)
            
            # 查找匹配的MIME类型
            for file_type, info in FILE_TYPES_CONFIG.items():
                if info.mime_types and mime_type in info.mime_types:
                    return file_type
            
            # 特殊处理Office文档
            if "vnd.openxmlformats-officedocument" in mime_type:
                if 'wordprocessingml' in mime_type:
                    return "docx"
                elif 'spreadsheetml' in mime_type:
                    return "excel"
                elif 'presentationml' in mime_type:
                    return "pptx"
                
        except ImportError:
            pass  # python-magic不可用
        
        # 方法2：使用扩展名
        extension = file_path.suffix.lower()
        if extension in self.EXTENSION_TO_TYPE:
            return self.EXTENSION_TO_TYPE[extension]
        
        # 方法3：尝试通过文件内容判断
        try:
            with open(file_path, 'rb') as f:
                header = f.read(1024)  # 读取文件头
            
            # 简单的魔术数字检测
            if header.startswith(b'%PDF'):
                return "pdf"
            elif header.startswith(b'PK\x03\x04'):  # ZIP文件（docx, xlsx, pptx都是ZIP格式）
                # 需要进一步检查内部结构
                return None  # 暂时无法确定具体类型
            elif b'{\\rtf' in header[:100]:
                return "docx"  # RTF文档
            
        except Exception:
            pass
            
        return None
    
    def check_dependencies(self, file_type: str) -> None:
        """检查文件类型所需的依赖是否可用"""
        info = FILE_TYPES_CONFIG.get(file_type)
        if not info or not info.requires:
            return
            
        missing_deps = []
        for dep in info.requires:
            if dep == "pdfminer" and not PDFMINER_AVAILABLE:
                missing_deps.append("pdfminer.six")
            elif dep == "docx2txt" and not DOCX2TXT_AVAILABLE:
                missing_deps.append("docx2txt")
            elif dep == "pandas" and not PANDAS_AVAILABLE:
                missing_deps.append("pandas")
            elif dep == "python-docx" and not PYTHON_DOCX_AVAILABLE:
                missing_deps.append("python-docx")
            elif dep == "python-pptx" and not PYTHON_PPTX_AVAILABLE:
                missing_deps.append("python-pptx")
                
        if missing_deps:
            raise DependencyMissingError(
                f"读取{file_type}文件需要安装: {', '.join(missing_deps)}"
            )
    
    def validate_file(self, file_path: Union[str, Path]) -> Tuple[Path, str]:
        """验证文件并返回标准化路径和文件类型"""
        file_path = Path(file_path)
        
        if not file_path.exists():
            raise FileNotFoundError(f"文件不存在: {file_path}")
            
        if not file_path.is_file():
            raise FileReaderError(f"不是文件: {file_path}")
            
        # 检查文件大小
        file_size = file_path.stat().st_size
        if file_size > self.max_file_size:
            raise FileTooLargeError(
                f"文件过大: {file_size:,} 字节 > {self.max_file_size:,} 字节限制"
            )
            
        # 检测文件类型
        file_type = self.detect_file_type(file_path)
        if not file_type:
            raise UnsupportedFileError(f"不支持的文件格式: {file_path}")
            
        # 检查文件类型特定的大小限制
        info = FILE_TYPES_CONFIG.get(file_type)
        if info and info.max_size and file_size > info.max_size:
            raise FileTooLargeError(
                f"{file_type}文件过大: {file_size:,} 字节 > {info.max_size:,} 字节限制"
            )
            
        return file_path, file_type
    
    def read_text_file(self, file_path: Path, encoding: Optional[str] = None) -> str:
        """Read text in the worker with optional explicit/detected encoding."""
        return self._parse_in_worker("text", file_path, encoding=encoding).content

    def _parse_pdf_result(self, file_path, max_length: Optional[int]) -> tuple[WorkerResult, bool]:
        """Extract text pages locally and OCR only blank pages, in original page order."""
        can_ocr_images = self.ocr_client is not None and hasattr(self.ocr_client, "recognize_images")
        result = self._parse_in_worker(
            "pdf", file_path, max_length=max_length,
            render_blank_pages=can_ocr_images, dpi=getattr(self.ocr_client, "dpi", 144),
        )
        if self.ocr_client is None:
            return result, False
        page_texts = result.pages
        default_label = f"{PaddleOCRVLClient.MODEL_VERSION} OCR (Markdown)"
        if page_texts is None:
            raise OcrError("invalid_response", "PDF worker 未返回分页结果")
        blank_pages = [index for index, text in enumerate(page_texts) if not text.strip()]
        if not blank_pages:
            return result, False
        if can_ocr_images:
            rendered_pages = result.recognition_pages
            images = result.recognition_images
            if rendered_pages is None or images is None or list(rendered_pages) != blank_pages:
                raise OcrError("render_error", "PDF worker 未返回对应空白页的图片")
            texts = self.ocr_client.recognize_images(list(images))
            if len(texts) != len(blank_pages):
                raise OcrError("invalid_response", "VLM 返回的页面数量不一致")
            ocr_pages = dict(zip(blank_pages, texts))
        else:
            ocr_pages = self.ocr_client.recognize_pdf_pages(file_path, page_indices=blank_pages)
            if not isinstance(ocr_pages, dict):
                raise OcrError("invalid_response", "OCR 未返回按页结果")
        merged = list(page_texts)
        for index in blank_pages:
            if index not in ocr_pages:
                raise OcrError("incomplete", f"OCR 缺少第 {index + 1} 页结果")
            merged[index] = str(ocr_pages[index]).strip()
        content = "\n\n".join(text for text in merged if text).strip()
        if not content:
            raise OcrError("empty", "OCR 未识别出文字")
        total_length = len(content)
        output_limit = max_length if max_length else 1_000_000
        if total_length > output_limit:
            content = content[:output_limit]
        label = getattr(self.ocr_client, "engine_label", default_label)
        return WorkerResult(content=content, total_length=total_length, pages=tuple(merged), engine_label=label), True

    def read_pdf_to_text(self, file_path: Path, max_length: int = 40000) -> str:
        """Extract embedded text in a worker, falling back to PaddleOCR-VL OCR."""
        result, _ = self._parse_pdf_result(file_path, max_length=max_length)
        return result.content

    def read_docx_to_text(self, file_path: Path) -> str:
        """Read DOCX/DOC inside the worker."""
        return self._parse_in_worker("docx", file_path).content

    def read_excel_to_text(self, file_path: Path) -> str:
        """Read Excel one worksheet at a time inside the worker."""
        return self._parse_in_worker("excel", file_path).content

    def read_csv_to_text(self, file_path: Path) -> str:
        """Read CSV/TSV inside the worker."""
        return self._parse_in_worker("csv", file_path).content

    def read_pptx_to_text(self, file_path: Path) -> str:
        """Read presentation slides inside the worker."""
        return self._parse_in_worker("pptx", file_path).content

    def read_file(self, file_path: Union[str, Path], 
                  max_length: Optional[int] = None) -> str:
        """
        读取文件的主要入口
        
        Args:
            file_path: 文件路径
            max_length: 最大返回长度（字符数），None表示不限制
            
        Returns:
            文件内容字符串
        """
        self.cleanup_temp_files()  # 清理之前的临时文件
        
        try:
            # 验证文件并获取文件类型
            file_path, file_type = self.validate_file(file_path)
            
            # 检查依赖
            # Guard compressed Office formats against oversized expansion.
            with file_path.open("rb") as header_file:
                zip_header = header_file.read(4).startswith(b"PK\x03\x04")
            if file_type in {"docx", "excel", "pptx"} and (
                file_path.suffix.lower() in {".docx", ".xlsx", ".xlsm", ".pptx", ".ods", ".odp"}
                or zip_header
            ):
                try:
                    with ZipFile(file_path) as archive:
                        entries = archive.infolist()
                        expanded = sum(entry.file_size for entry in entries)
                        if len(entries) > 2000 or expanded > 80 * 1024 * 1024:
                            raise FileReaderError("Office 文件解压后体积过大")
                        for entry in entries:
                            if entry.file_size > 40 * 1024 * 1024:
                                raise FileReaderError("Office 文件内部条目过大")
                            if entry.flag_bits & 1:
                                raise FileReaderError("暂不支持加密的 Office 文件")
                            if (
                                entry.file_size > 1024 * 1024
                                and entry.file_size > max(entry.compress_size, 1) * 400
                            ):
                                raise FileReaderError("Office 文件压缩比例异常")
                except BadZipFile as exc:
                    raise FileReaderError("不是有效的 Office 文档") from exc

            self.check_dependencies(file_type)
            
            # 本地格式在独立、受资源限制的进程中解析；父进程只做轻量预检。
            # 图片 PDF 无文字层时，再委托独立的 PaddleOCR-VL-1.8 服务转写。
            used_ocr = False
            if file_type == "pdf":
                result, used_ocr = self._parse_pdf_result(file_path, max_length=max_length)
            else:
                result = self._parse_in_worker(file_type, file_path, max_length=max_length)
            content = result.content
            if not content or not content.strip():
                hint = "图片 PDF 可启用 PaddleOCR-VL-1.8 OCR" if file_type == "pdf" else "请检查文档内容"
                raise FileReaderError(f"文件没有可提取的文字（{hint}）")

            # 截断在 worker 中完成，避免把超大提取结果传入父进程的管道。
            if max_length and result.total_length > max_length:
                content += f"\n\n[内容截断，总长度: {result.total_length:,} 字符]"
            
            # 添加文件信息
            ocr_label = getattr(result, "engine_label", f"{PaddleOCRVLClient.MODEL_VERSION} OCR (Markdown)")
            ocr_note = f"解析方式: {ocr_label}\n" if used_ocr else ""
            file_info = (
                f"\n\n{'='*60}\n"
                f"文件名: {file_path.name}\n"
                f"文件类型: {file_type}\n"
                f"{ocr_note}"
                f"文件大小: {file_path.stat().st_size:,} 字节\n"
                f"读取时间: {dt.now().strftime('%Y-%m-%d %H:%M:%S')}\n"  # 使用dt.now()
                f"{'='*60}"
            )
            
            return content + file_info
            
        except FileReaderError:
            raise  # 重新抛出已知错误
        except Exception as e:
            # Do not interpolate untrusted exception text, paths, or contents.
            raise FileReaderError(
                f"读取文件时发生未知错误（{type(e).__name__}）"
            ) from e

# 全局文件读取器实例
_file_reader = FileReader()

# 向后兼容的函数
def read_any_file_to_text(file_path: str, max_length: Optional[int] = None) -> str:
    """兼容旧版本的函数"""
    try:
        return _file_reader.read_file(file_path, max_length)
    except FileReaderError as e:
        return f"读取文件失败: {str(e)}"
    except Exception as e:
        return f"读取文件时发生错误: {str(e)}"