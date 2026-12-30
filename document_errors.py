"""Errors shared by the plugin and its isolated document worker."""


class FileReaderError(Exception):
    """Base class for errors that are safe to report to the plugin caller."""


class UnsupportedFileError(FileReaderError):
    """The file format is not supported."""


class FileTooLargeError(FileReaderError):
    """The file exceeds a configured size limit."""


class DependencyMissingError(FileReaderError):
    """A parser dependency is not installed."""


class OcrError(FileReaderError):
    """PaddleOCR-VL image-PDF conversion failed for a safe, loggable reason."""

    def __init__(self, reason: str, message: str) -> None:
        self.reason = reason
        super().__init__(message)


class ResourceLimitError(FileReaderError):
    """Parsing was stopped because a worker resource budget was exceeded."""

    def __init__(self, resource: str, limit: str) -> None:
        self.resource = resource
        self.limit = limit
        labels = {"cpu": "CPU 时间", "memory": "内存", "wall": "运行时间"}
        label = labels.get(resource, resource)
        super().__init__(f"文档解析超过资源限制（{label}: {limit}）")
