"""Supervise each untrusted document parse in a disposable worker process."""

from __future__ import annotations

import ctypes
import json
import math
import os
import signal
import subprocess
import sys
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from .document_errors import DependencyMissingError, FileReaderError, FileTooLargeError, ResourceLimitError, UnsupportedFileError

# A worker normally spends well below one second parsing a 40,000-character document.
# These budgets leave headroom for cold imports and small VMs without letting one
# crafted upload monopolize the bot process.
DEFAULT_CPU_LIMIT_SECONDS = 5.0
DEFAULT_WALL_TIMEOUT_SECONDS = 10.0
DEFAULT_MEMORY_LIMIT_BYTES = 512 * 1024 * 1024
DEFAULT_MONITOR_INTERVAL_SECONDS = 0.01
WORKER_MEMORY_EXIT_CODE = 20
WORKER_KILLED_EXIT_CODE = 21


@dataclass(frozen=True)
class WorkerResult:
    content: str
    total_length: int
    pages: Optional[tuple[str, ...]] = None
    engine_label: Optional[str] = None
    recognition_pages: Optional[tuple[int, ...]] = None
    recognition_images: Optional[tuple[str, ...]] = None


def _format_memory_limit(limit_bytes: int) -> str:
    if limit_bytes >= 1024 * 1024:
        return f"{limit_bytes / (1024 * 1024):g} MiB"
    return f"{limit_bytes:,} 字节"


if os.name == "nt":
    from ctypes import wintypes

    class _BasicLimitInformation(ctypes.Structure):
        _fields_ = [
            ("PerProcessUserTimeLimit", ctypes.c_int64),
            ("PerJobUserTimeLimit", ctypes.c_int64),
            ("LimitFlags", wintypes.DWORD),
            ("MinimumWorkingSetSize", ctypes.c_size_t),
            ("MaximumWorkingSetSize", ctypes.c_size_t),
            ("ActiveProcessLimit", wintypes.DWORD),
            ("Affinity", ctypes.c_size_t),
            ("PriorityClass", wintypes.DWORD),
            ("SchedulingClass", wintypes.DWORD),
        ]

    class _IoCounters(ctypes.Structure):
        _fields_ = [
            ("ReadOperationCount", ctypes.c_uint64),
            ("WriteOperationCount", ctypes.c_uint64),
            ("OtherOperationCount", ctypes.c_uint64),
            ("ReadTransferCount", ctypes.c_uint64),
            ("WriteTransferCount", ctypes.c_uint64),
            ("OtherTransferCount", ctypes.c_uint64),
        ]

    class _ExtendedLimitInformation(ctypes.Structure):
        _fields_ = [
            ("BasicLimitInformation", _BasicLimitInformation),
            ("IoInfo", _IoCounters),
            ("ProcessMemoryLimit", ctypes.c_size_t),
            ("JobMemoryLimit", ctypes.c_size_t),
            ("PeakProcessMemoryUsed", ctypes.c_size_t),
            ("PeakJobMemoryUsed", ctypes.c_size_t),
        ]

    class _FileTime(ctypes.Structure):
        _fields_ = [("dwLowDateTime", wintypes.DWORD), ("dwHighDateTime", wintypes.DWORD)]

    class _ProcessMemoryCountersEx(ctypes.Structure):
        _fields_ = [
            ("cb", wintypes.DWORD),
            ("PageFaultCount", wintypes.DWORD),
            ("PeakWorkingSetSize", ctypes.c_size_t),
            ("WorkingSetSize", ctypes.c_size_t),
            ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
            ("QuotaPagedPoolUsage", ctypes.c_size_t),
            ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
            ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
            ("PagefileUsage", ctypes.c_size_t),
            ("PeakPagefileUsage", ctypes.c_size_t),
            ("PrivateUsage", ctypes.c_size_t),
        ]

    _KERNEL32 = ctypes.WinDLL("kernel32", use_last_error=True)
    _PSAPI = ctypes.WinDLL("psapi", use_last_error=True)
    _NTDLL = ctypes.WinDLL("ntdll")
    _HANDLE = wintypes.HANDLE
    _KERNEL32.CreateJobObjectW.argtypes = [ctypes.c_void_p, wintypes.LPCWSTR]
    _KERNEL32.CreateJobObjectW.restype = _HANDLE
    _KERNEL32.SetInformationJobObject.argtypes = [_HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD]
    _KERNEL32.SetInformationJobObject.restype = wintypes.BOOL
    _KERNEL32.AssignProcessToJobObject.argtypes = [_HANDLE, _HANDLE]
    _KERNEL32.AssignProcessToJobObject.restype = wintypes.BOOL
    _KERNEL32.TerminateJobObject.argtypes = [_HANDLE, wintypes.UINT]
    _KERNEL32.TerminateJobObject.restype = wintypes.BOOL
    _KERNEL32.GetProcessTimes.argtypes = [_HANDLE, ctypes.POINTER(_FileTime), ctypes.POINTER(_FileTime), ctypes.POINTER(_FileTime), ctypes.POINTER(_FileTime)]
    _KERNEL32.GetProcessTimes.restype = wintypes.BOOL
    _KERNEL32.CloseHandle.argtypes = [_HANDLE]
    _KERNEL32.CloseHandle.restype = wintypes.BOOL
    _NTDLL.NtResumeProcess.argtypes = [_HANDLE]
    _NTDLL.NtResumeProcess.restype = wintypes.LONG
    _PSAPI.GetProcessMemoryInfo.argtypes = [_HANDLE, ctypes.c_void_p, wintypes.DWORD]
    _PSAPI.GetProcessMemoryInfo.restype = wintypes.BOOL

    _CREATE_SUSPENDED = 0x00000004
    _CREATE_NO_WINDOW = 0x08000000
    _JOB_OBJECT_EXTENDED_LIMIT_INFORMATION = 9
    _JOB_OBJECT_LIMIT_JOB_TIME = 0x00000004
    _JOB_OBJECT_LIMIT_PROCESS_TIME = 0x00000002
    _JOB_OBJECT_LIMIT_JOB_MEMORY = 0x00000200
    _JOB_OBJECT_LIMIT_PROCESS_MEMORY = 0x00000100
    _JOB_OBJECT_LIMIT_DIE_ON_UNHANDLED_EXCEPTION = 0x00000400
    _JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x00002000

    class _WindowsJob:
        """Kill-on-close job with OS-enforced user CPU and committed-memory caps."""

        def __init__(self, *, cpu_limit: float, memory_limit: int):
            handle = _KERNEL32.CreateJobObjectW(None, None)
            if not handle:
                raise ctypes.WinError(ctypes.get_last_error())
            self.handle = handle
            try:
                info = _ExtendedLimitInformation()
                ticks = max(1, int(math.ceil(cpu_limit * 10_000_000)))
                info.BasicLimitInformation.PerProcessUserTimeLimit = ticks
                info.BasicLimitInformation.PerJobUserTimeLimit = ticks
                info.BasicLimitInformation.LimitFlags = (
                    _JOB_OBJECT_LIMIT_PROCESS_TIME
                    | _JOB_OBJECT_LIMIT_JOB_TIME
                    | _JOB_OBJECT_LIMIT_PROCESS_MEMORY
                    | _JOB_OBJECT_LIMIT_JOB_MEMORY
                    | _JOB_OBJECT_LIMIT_DIE_ON_UNHANDLED_EXCEPTION
                    | _JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
                )
                info.ProcessMemoryLimit = memory_limit
                info.JobMemoryLimit = memory_limit
                ok = _KERNEL32.SetInformationJobObject(
                    self.handle, _JOB_OBJECT_EXTENDED_LIMIT_INFORMATION,
                    ctypes.byref(info), ctypes.sizeof(info),
                )
                if not ok:
                    raise ctypes.WinError(ctypes.get_last_error())
            except Exception:
                self.close()
                raise

        def assign(self, process_handle) -> bool:
            return bool(_KERNEL32.AssignProcessToJobObject(self.handle, process_handle))

        def terminate(self) -> None:
            if self.handle:
                _KERNEL32.TerminateJobObject(self.handle, WORKER_KILLED_EXIT_CODE)

        def close(self) -> None:
            if self.handle:
                handle, self.handle = self.handle, None
                _KERNEL32.CloseHandle(handle)

    def _resume_process(process_handle) -> bool:
        return _NTDLL.NtResumeProcess(process_handle) >= 0

    def _windows_process_usage(process_handle) -> Optional[tuple[float, int]]:
        creation, exit_time, kernel, user = _FileTime(), _FileTime(), _FileTime(), _FileTime()
        if not _KERNEL32.GetProcessTimes(process_handle, ctypes.byref(creation), ctypes.byref(exit_time), ctypes.byref(kernel), ctypes.byref(user)):
            return None
        kernel_ticks = (kernel.dwHighDateTime << 32) | kernel.dwLowDateTime
        user_ticks = (user.dwHighDateTime << 32) | user.dwLowDateTime
        counters = _ProcessMemoryCountersEx()
        counters.cb = ctypes.sizeof(counters)
        if not _PSAPI.GetProcessMemoryInfo(process_handle, ctypes.byref(counters), counters.cb):
            return None
        cpu_seconds = (kernel_ticks + user_ticks) / 10_000_000
        memory_bytes = max(int(counters.WorkingSetSize), int(counters.PrivateUsage))
        return cpu_seconds, memory_bytes


def _posix_process_usage(pid: int) -> Optional[tuple[float, int]]:
    """Read Linux procfs counters without adding a psutil runtime dependency."""
    try:
        stat = Path(f"/proc/{pid}/stat").read_text(encoding="ascii")
        fields = stat.rsplit(")", 1)[1].split()
        ticks = int(fields[11]) + int(fields[12])
        cpu_seconds = ticks / os.sysconf("SC_CLK_TCK")
        statm = Path(f"/proc/{pid}/statm").read_text(encoding="ascii").split()
        memory_bytes = int(statm[1]) * os.sysconf("SC_PAGE_SIZE")
        return cpu_seconds, memory_bytes
    except (OSError, ValueError, IndexError):
        return None


class DocumentSandbox:
    """Run one parse in a fresh Python process and enforce its resource budget."""

    def __init__(
        self,
        *,
        cpu_limit_seconds: float = DEFAULT_CPU_LIMIT_SECONDS,
        wall_timeout_seconds: float = DEFAULT_WALL_TIMEOUT_SECONDS,
        memory_limit_bytes: int = DEFAULT_MEMORY_LIMIT_BYTES,
        monitor_interval_seconds: float = DEFAULT_MONITOR_INTERVAL_SECONDS,
    ) -> None:
        for name, value in (("cpu_limit_seconds", cpu_limit_seconds), ("wall_timeout_seconds", wall_timeout_seconds), ("memory_limit_bytes", memory_limit_bytes), ("monitor_interval_seconds", monitor_interval_seconds)):
            if not isinstance(value, (int, float)) or isinstance(value, bool) or not math.isfinite(value) or value <= 0:
                raise ValueError(f"{name} must be a positive finite number")
        self.cpu_limit_seconds = float(cpu_limit_seconds)
        self.wall_timeout_seconds = float(wall_timeout_seconds)
        self.memory_limit_bytes = int(memory_limit_bytes)
        self.monitor_interval_seconds = float(monitor_interval_seconds)
        self._worker = str(Path(__file__).resolve().with_name("document_worker.py"))
        # Keep numeric libraries single-threaded inside a worker. A document must
        # not fan out into a large OpenBLAS/MKL thread pool, and the lower peak
        # memory also avoids native allocation aborts at tight memory budgets.
        self._worker_env = os.environ.copy()
        for variable in (
            "OPENBLAS_NUM_THREADS", "OMP_NUM_THREADS", "MKL_NUM_THREADS",
            "NUMEXPR_NUM_THREADS", "VECLIB_MAXIMUM_THREADS",
        ):
            self._worker_env[variable] = "1"
        self._worker_env.setdefault("MALLOC_ARENA_MAX", "2")

    def _limit_text(self, resource: str) -> str:
        if resource == "memory":
            return _format_memory_limit(self.memory_limit_bytes)
        seconds = self.cpu_limit_seconds if resource == "cpu" else self.wall_timeout_seconds
        return f"{seconds:g} 秒"

    def _resource_error(self, resource: str) -> ResourceLimitError:
        return ResourceLimitError(resource, self._limit_text(resource))

    @staticmethod
    def _error_from_worker(kind: str, message: str) -> FileReaderError:
        error_types = {
            "UnsupportedFileError": UnsupportedFileError,
            "FileTooLargeError": FileTooLargeError,
            "DependencyMissingError": DependencyMissingError,
        }
        return error_types.get(kind, FileReaderError)(message)

    def parse(self, file_path: str | Path, file_type: str, max_length: Optional[int] = None, encoding: Optional[str] = None, *, render_blank_pages: bool = False, dpi: int = 144) -> WorkerResult:
        request = {
            "path": os.path.abspath(os.fspath(file_path)),
            "file_type": file_type,
            "max_length": max_length,
            "encoding": encoding,
            "render_blank_pages": render_blank_pages,
            "dpi": dpi,
            "cpu_limit_seconds": self.cpu_limit_seconds,
            "memory_limit_bytes": self.memory_limit_bytes,
        }
        payload = json.dumps(request, ensure_ascii=True, separators=(",", ":")).encode("ascii")
        creationflags = 0
        job = None
        if os.name == "nt":
            creationflags = _CREATE_NO_WINDOW
            try:
                job = _WindowsJob(cpu_limit=self.cpu_limit_seconds, memory_limit=self.memory_limit_bytes)
            except OSError as exc:
                # Fail closed: without the job's memory backstop, a native
                # allocation abort could escape before the polling sampler.
                raise FileReaderError("无法启动受资源限制的文档解析进程") from exc
            creationflags |= _CREATE_SUSPENDED
        try:
            process = subprocess.Popen(
                [sys.executable or "python", "-E", self._worker],
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.DEVNULL,
                env=self._worker_env,
                creationflags=creationflags,
                start_new_session=os.name == "posix",
            )
        except Exception:
            if job is not None:
                job.close()
            raise

        process_handle = getattr(process, "_handle", None) if os.name == "nt" else None
        job_enforced = False
        if job is not None:
            if not job.assign(process_handle):
                # Fail closed, including when a restrictive parent job refuses a
                # nested job. The suspended child has executed no parser code.
                process.kill()
                process.wait()
                job.close()
                raise FileReaderError("无法把文档解析进程纳入资源限制")
            job_enforced = True
            if not _resume_process(process_handle):
                job.terminate()
                process.wait()
                job.close()
                raise FileReaderError("文档解析进程启动失败")

        stop = threading.Event()
        reason_lock = threading.Lock()
        breach: dict[str, Optional[str]] = {"reason": None}

        def terminate_worker(resource: Optional[str] = None) -> None:
            if resource is not None:
                with reason_lock:
                    if breach["reason"] is None:
                        breach["reason"] = resource
            if job is not None:
                job.terminate()
            elif os.name == "posix":
                try:
                    os.killpg(process.pid, signal.SIGKILL)
                except (ProcessLookupError, PermissionError):
                    pass
            else:
                try:
                    process.kill()
                except OSError:
                    pass

        deadline = time.monotonic() + self.wall_timeout_seconds

        def monitor() -> None:
            while not stop.wait(self.monitor_interval_seconds):
                if process.poll() is not None:
                    return
                if time.monotonic() >= deadline:
                    terminate_worker("wall")
                    return
                if os.name == "nt":
                    usage = _windows_process_usage(process_handle)
                elif os.name == "posix":
                    usage = _posix_process_usage(process.pid)
                else:
                    usage = None
                if usage is None:
                    continue
                cpu_seconds, memory_bytes = usage
                if cpu_seconds > self.cpu_limit_seconds:
                    terminate_worker("cpu")
                    return
                if memory_bytes > self.memory_limit_bytes:
                    terminate_worker("memory")
                    return

        watcher = threading.Thread(target=monitor, name="document-sandbox-monitor", daemon=True)
        watcher.start()
        stdout = b""
        timed_out = False
        try:
            stdout, _ = process.communicate(input=payload, timeout=self.wall_timeout_seconds)
        except subprocess.TimeoutExpired:
            timed_out = True
            terminate_worker("wall")
            try:
                stdout, _ = process.communicate(timeout=1)
            except subprocess.TimeoutExpired:
                terminate_worker()
                process.kill()
                process.wait()
                stdout = b""
        finally:
            stop.set()
            watcher.join(timeout=max(1.0, self.monitor_interval_seconds * 4))
            if process.poll() is None:
                terminate_worker()
                try:
                    process.wait(timeout=2)
                except subprocess.TimeoutExpired:
                    process.kill()
                    process.wait()
            if job is not None:
                job.close()
            if process.stdout is not None:
                process.stdout.close()
            if process.stdin is not None:
                process.stdin.close()

        returncode = process.returncode
        with reason_lock:
            sampled_reason = breach["reason"]

        if returncode == 0:
            try:
                response = json.loads(stdout.decode("ascii"))
            except (UnicodeDecodeError, json.JSONDecodeError) as exc:
                raise FileReaderError("文档解析进程返回了无效结果") from exc
            if response.get("ok") is True:
                content = response.get("content")
                total_length = response.get("total_length")
                pages = response.get("pages")
                if pages is not None and (not isinstance(pages, list) or not all(isinstance(text, str) for text in pages)):
                    raise FileReaderError("文档解析进程返回了无效页面结果")
                recognition_pages = response.get("recognition_pages")
                recognition_images = response.get("recognition_images")
                if recognition_pages is not None or recognition_images is not None:
                    if (not isinstance(recognition_pages, list) or not isinstance(recognition_images, list)
                            or not recognition_pages or len(recognition_pages) != len(recognition_images)
                            or not all(isinstance(index, int) and not isinstance(index, bool) for index in recognition_pages)
                            or not all(isinstance(image, str) for image in recognition_images)):
                        raise FileReaderError("文档解析进程返回了无效渲染结果")
                if not isinstance(content, str) or not isinstance(total_length, int) or total_length < len(content):
                    raise FileReaderError("文档解析进程返回了无效结果")
                return WorkerResult(
                    content=content, total_length=total_length,
                    pages=tuple(pages) if pages is not None else None,
                    recognition_pages=tuple(recognition_pages) if recognition_pages is not None else None,
                    recognition_images=tuple(recognition_images) if recognition_images is not None else None,
                )
            message = str(response.get("message") or "读取文件失败")
            raise self._error_from_worker(str(response.get("kind") or "FileReaderError"), message)

        if sampled_reason is not None:
            raise self._resource_error(sampled_reason)
        if returncode == WORKER_MEMORY_EXIT_CODE:
            raise self._resource_error("memory")
        if returncode == WORKER_KILLED_EXIT_CODE:
            # Parent-initiated job termination without an observed sample is
            # normally the worker job's own CPU/memory quota.
            raise self._resource_error("cpu")
        if os.name == "posix" and returncode == -signal.SIGXCPU:
            raise self._resource_error("cpu")
        if timed_out:
            raise self._resource_error("wall")
        # A native allocation failure inside an enforced Job Object (for
        # example OpenBLAS aborting) exits without the Python error envelope.
        # Every ordinary parser exception is caught by the worker and emitted as
        # JSON on exit code 0, so such a quota-induced exit is a memory stop.
        if os.name == "nt" and job_enforced:
            raise self._resource_error("memory")
        raise FileReaderError(f"文档解析进程异常退出（代码 {returncode}）")
