from __future__ import annotations

import ctypes
import logging
import multiprocessing
import os
import queue
import shutil
import subprocess
import tempfile
import time
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, Callable, Protocol

import fitz
import psutil
from filelock import FileLock, Timeout as FileLockTimeout


logger = logging.getLogger(__name__)


class ConversionError(RuntimeError):
    """Raised when no configured converter can create a valid PDF."""


class ProcessCleanupError(ConversionError):
    """Raised when converter processes or temporary files cannot be cleaned."""


class Converter(Protocol):
    def convert(self, source: Path, destination: Path) -> bool: ...


def _remove_temporary_directory(path: Path, attempts: int = 3) -> None:
    last_error: Exception | None = None
    for attempt in range(attempts):
        try:
            shutil.rmtree(path)
            return
        except Exception as error:
            last_error = error
            if attempt + 1 < attempts:
                time.sleep(0.05 * (attempt + 1))

    assert last_error is not None
    raise ProcessCleanupError(
        f"Could not clean temporary conversion directory {path}: "
        f"{type(last_error).__name__}: {last_error}"
    ) from last_error


def _windows_pid_exists(pid: int) -> bool | None:
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        open_process = kernel32.OpenProcess
        open_process.argtypes = [ctypes.c_uint32, ctypes.c_int, ctypes.c_uint32]
        open_process.restype = ctypes.c_void_p
        close_handle = kernel32.CloseHandle
        close_handle.argtypes = [ctypes.c_void_p]
        close_handle.restype = ctypes.c_int
        get_exit_code = kernel32.GetExitCodeProcess
        get_exit_code.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_uint32)]
        get_exit_code.restype = ctypes.c_int
        handle = open_process(0x1000, False, pid)
        if handle:
            exit_code = ctypes.c_uint32()
            try:
                if get_exit_code(handle, ctypes.byref(exit_code)):
                    return exit_code.value == 259
                return None
            finally:
                close_handle(handle)
        if ctypes.get_last_error() == 87:
            return False
    except (AttributeError, OSError):
        pass
    return None


def _run_windows_taskkill(pid: int, label: str) -> str | None:
    try:
        result = subprocess.run(
            ["taskkill", "/PID", str(pid), "/T", "/F"],
            capture_output=True,
            check=False,
            timeout=30,
        )
    except (OSError, subprocess.TimeoutExpired) as error:
        return f"{label} taskkill failed: {type(error).__name__}: {error}"
    if result.returncode != 0:
        return f"{label} taskkill returned {result.returncode} for PID {pid}"
    return None


def _confirm_taskkill_cleanup(pid: int, failure: str | None) -> None:
    if failure is None:
        return
    exists = _windows_pid_exists(pid)
    if exists is not False:
        status = "still exists" if exists else "existence could not be confirmed"
        raise ProcessCleanupError(f"{failure}; PID {pid} {status}")
    logger.warning("%s, but PID no longer exists", failure)


def _word_process_ids() -> set[int]:
    import win32api
    import win32con
    import win32process

    process_ids: set[int] = set()
    access = win32con.PROCESS_QUERY_INFORMATION | win32con.PROCESS_VM_READ
    for pid in win32process.EnumProcesses():
        try:
            handle = win32api.OpenProcess(access, False, pid)
            try:
                executable = win32process.GetModuleFileNameEx(handle, 0)
            finally:
                handle.Close()
        except Exception:
            continue
        if executable.lower().endswith("winword.exe"):
            process_ids.add(pid)
    return process_ids


def _list_worker_descendant_word_pids(
    worker_pid: int, excluded_pids: set[int]
) -> set[int]:
    owned_pids: set[int] = set()
    for process in psutil.process_iter(["pid", "name"]):
        pid = process.info["pid"]
        name = process.info["name"] or ""
        if pid in excluded_pids or name.casefold() != "winword.exe":
            continue
        try:
            ancestor_pids = {ancestor.pid for ancestor in process.parents()}
        except psutil.Error:
            continue
        if worker_pid in ancestor_pids:
            owned_pids.add(pid)
    return owned_pids


def _resolve_word_pid(
    word: Any, previous_process_ids: set[int], document: Any = None
) -> int:
    import win32process

    document_window = (
        getattr(document, "ActiveWindow", None) if document is not None else None
    )
    for owner in (word, document_window):
        if owner is None:
            continue
        try:
            _, pid = win32process.GetWindowThreadProcessId(owner.Hwnd)
            return pid
        except AttributeError:
            continue

    owned_process_ids = (
        _list_worker_descendant_word_pids(os.getpid(), previous_process_ids)
        - previous_process_ids
    )
    if len(owned_process_ids) == 1:
        return owned_process_ids.pop()
    raise ProcessCleanupError(
        "Could not identify exactly one Microsoft Word process proven to be "
        "a worker descendant after DispatchEx"
    )


def _word_com_worker(source: str, destination: str, pid_queue: Any) -> None:
    import pythoncom

    pythoncom.CoInitialize()
    word = None
    document = None
    try:
        import win32com.client

        previous_word_process_ids = _word_process_ids()
        destination_path = Path(destination)
        destination_path.parent.mkdir(parents=True, exist_ok=True)
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        document = word.Documents.Open(str(Path(source).resolve()), ReadOnly=True)
        word_pid = _resolve_word_pid(word, previous_word_process_ids, document)
        pid_queue.put(("pid", word_pid))
        document.ExportAsFixedFormat(str(destination_path.resolve()), 17)
    finally:
        cleanup_failures: list[str] = []
        if document is not None:
            try:
                document.Close(False)
            except Exception as error:
                cleanup_failures.append(
                    f"document.Close failed: {type(error).__name__}: {error}"
                )
        if word is not None:
            try:
                word.Quit()
            except Exception as error:
                cleanup_failures.append(
                    f"word.Quit failed: {type(error).__name__}: {error}"
                )
        cleanup_error = "; ".join(cleanup_failures) or None
        pid_queue.put(("cleanup", cleanup_error))
        pythoncom.CoUninitialize()
        if cleanup_error is not None:
            raise ProcessCleanupError(cleanup_error)


class WordComConverter:
    def __init__(
        self,
        timeout: float = 120,
        process_context: Any = None,
        list_word_pids: Callable[[], set[int]] | None = None,
        list_worker_word_pids: Callable[[int, set[int]], set[int]] | None = None,
        lock_path: Path | None = None,
        lock_timeout: float = 30,
    ) -> None:
        self.timeout = timeout
        self.process_context = process_context or multiprocessing.get_context("spawn")
        self._list_word_pids = list_word_pids or _word_process_ids
        self._list_worker_word_pids = (
            list_worker_word_pids or _list_worker_descendant_word_pids
        )
        self.lock_path = lock_path
        self.lock_timeout = lock_timeout

    def convert(self, source: Path, destination: Path) -> bool:
        destination.parent.mkdir(parents=True, exist_ok=True)
        lock_path = self.lock_path or destination.parent / ".word-conversion.lock"
        try:
            with FileLock(lock_path).acquire(timeout=self.lock_timeout):
                return self._convert_locked(source, destination)
        except FileLockTimeout as error:
            raise ConversionError(
                f"Word conversion lock timeout: {lock_path}"
            ) from error

    def _convert_locked(self, source: Path, destination: Path) -> bool:
        pid_queue = self.process_context.Queue()
        process = None
        word_pid = None
        cleanup_reported = False
        cleanup_error = None
        timed_out = False
        conversion_succeeded = False
        preexisting_word_pids: set[int] = set()
        owned_word_pids: set[int] = set()
        ownership_error: ProcessCleanupError | None = None
        try:
            preexisting_word_pids = self._list_word_pids()
            process = self.process_context.Process(
                target=_word_com_worker,
                args=(str(source), str(destination), pid_queue),
            )
            process.start()
            deadline = time.monotonic() + self.timeout
            while process.is_alive():
                word_pid, cleanup_reported, cleanup_error = self._read_word_events(
                    pid_queue, word_pid, cleanup_reported, cleanup_error
                )
                remaining = deadline - time.monotonic()
                if remaining <= 0:
                    timed_out = True
                    break
                process.join(min(0.1, remaining))
            word_pid, cleanup_reported, cleanup_error = self._read_word_events(
                pid_queue, word_pid, cleanup_reported, cleanup_error
            )
            if timed_out and word_pid is None and process.is_alive():
                try:
                    owned_word_pids = (
                        self._list_worker_word_pids(
                            process.pid, preexisting_word_pids
                        )
                        - preexisting_word_pids
                    )
                except Exception as error:
                    ownership_error = ProcessCleanupError(
                        "Could not determine ownership of Word processes after "
                        f"worker timeout: {type(error).__name__}: {error}"
                    )
            if timed_out and word_pid is None and not owned_word_pids:
                ownership_error = ownership_error or ProcessCleanupError(
                    "Word worker timed out before reporting its PID; no Word process "
                    "could be proven to belong to this worker. The user may need to "
                    "check Word manually."
                )
            if process.is_alive():
                self._stop_worker_process(process)
            conversion_succeeded = (
                not timed_out and process.exitcode == 0 and destination.exists()
            )
        except ConversionError:
            raise
        except Exception:
            conversion_succeeded = False
        finally:
            pending_cleanup_error: ProcessCleanupError | None = None
            if process is not None:
                if process.is_alive():
                    try:
                        self._stop_worker_process(process)
                    except ProcessCleanupError as error:
                        pending_cleanup_error = error
                word_pid, cleanup_reported, cleanup_error = self._read_word_events(
                    pid_queue, word_pid, cleanup_reported, cleanup_error
                )

            forced_word_cleanup = False
            if word_pid is not None:
                try:
                    forced_word_cleanup = self._ensure_word_pid_stopped(word_pid)
                except ProcessCleanupError as error:
                    pending_cleanup_error = pending_cleanup_error or error
            else:
                for owned_word_pid in sorted(owned_word_pids):
                    try:
                        self._ensure_word_pid_stopped(owned_word_pid)
                    except ProcessCleanupError as error:
                        pending_cleanup_error = pending_cleanup_error or error
                pending_cleanup_error = pending_cleanup_error or ownership_error

            if process is not None:
                try:
                    process.close()
                except Exception as error:
                    logger.error("Failed to close Word worker handle: %s", error)
            try:
                pid_queue.close()
                pid_queue.join_thread()
            except Exception as error:
                logger.error("Failed to close Word PID queue: %s", error)

            if pending_cleanup_error is not None:
                raise pending_cleanup_error
            if cleanup_error is not None:
                raise ProcessCleanupError(cleanup_error)
            if word_pid is not None and not cleanup_reported and not timed_out:
                raise ProcessCleanupError(
                    f"Word worker did not report cleanup status for PID {word_pid}"
                )
            if forced_word_cleanup and conversion_succeeded:
                raise ProcessCleanupError(
                    f"Word PID {word_pid} required forced cleanup after conversion"
                )

        return conversion_succeeded

    @staticmethod
    def _read_word_events(
        pid_queue: Any,
        current_pid: int | None,
        cleanup_reported: bool,
        cleanup_error: str | None,
    ) -> tuple[int | None, bool, str | None]:
        try:
            while True:
                event = pid_queue.get_nowait()
                if isinstance(event, tuple) and len(event) == 2:
                    kind, value = event
                    if kind == "pid":
                        current_pid = int(value)
                    elif kind == "cleanup":
                        cleanup_reported = True
                        cleanup_error = None if value is None else str(value)
                elif isinstance(event, int):
                    current_pid = event
        except queue.Empty:
            return current_pid, cleanup_reported, cleanup_error

    @staticmethod
    def _stop_worker_process(process: Any) -> None:
        if process.is_alive():
            process.terminate()
        process.join(5)
        if process.is_alive():
            process.kill()
        process.join(5)
        if process.is_alive():
            raise ProcessCleanupError(
                f"Word worker {process.pid} is still alive after kill"
            )

    @staticmethod
    def _ensure_word_pid_stopped(word_pid: int) -> bool:
        if _windows_pid_exists(word_pid) is False:
            return False

        for _ in range(100):
            time.sleep(0.1)
            if _windows_pid_exists(word_pid) is False:
                return False

        if os.name != "nt":
            raise ProcessCleanupError(
                f"Word PID {word_pid} existence could not be confirmed"
            )

        taskkill_failure = _run_windows_taskkill(word_pid, "Word cleanup")
        for _ in range(10):
            exists = _windows_pid_exists(word_pid)
            if exists is False:
                if taskkill_failure is not None:
                    logger.warning("%s, but PID no longer exists", taskkill_failure)
                return True
            time.sleep(0.1)

        status = "still exists" if exists else "existence could not be confirmed"
        failure = taskkill_failure or "Word cleanup taskkill did not remove process"
        raise ProcessCleanupError(f"{failure}; PID {word_pid} {status}")


class LibreOfficeConverter:
    def __init__(self, executable: str = "soffice") -> None:
        self.executable = executable

    def convert(self, source: Path, destination: Path) -> bool:
        executable = shutil.which(self.executable)
        if executable is None:
            return False

        destination.parent.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(
            prefix=".libreoffice-", dir=destination.parent
        ) as temporary_directory:
            temporary_path = Path(temporary_directory)
            output_directory = temporary_path / "output"
            profile_directory = temporary_path / "profile"
            output_directory.mkdir()
            profile_directory.mkdir()
            command = [
                executable,
                f"-env:UserInstallation={profile_directory.resolve().as_uri()}",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(output_directory),
                str(source),
            ]
            try:
                process = subprocess.Popen(
                    command,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                )
            except OSError:
                return False

            try:
                try:
                    process.communicate(timeout=120)
                except subprocess.TimeoutExpired:
                    self._stop_timed_out_process(process)
                    return False
            finally:
                for stream in (process.stdout, process.stderr):
                    if stream is not None:
                        stream.close()

            produced = output_directory / f"{source.stem}.pdf"
            if process.returncode != 0 or not produced.exists():
                return False
            os.replace(produced, destination)
            return True

    @staticmethod
    def _stop_timed_out_process(process: Any) -> None:
        taskkill_failure = None
        if os.name == "nt":
            taskkill_failure = _run_windows_taskkill(
                process.pid, "LibreOffice cleanup"
            )
        elif process.poll() is None:
            process.terminate()

        try:
            process.wait(timeout=5)
        except subprocess.TimeoutExpired:
            if process.poll() is None:
                process.kill()
            try:
                process.wait(timeout=5)
            except subprocess.TimeoutExpired as error:
                raise ProcessCleanupError(
                    f"LibreOffice process {process.pid} is still alive after kill"
                ) from error
        if process.poll() is None:
            raise ProcessCleanupError(
                f"LibreOffice process {process.pid} is still alive after cleanup"
            )
        _confirm_taskkill_cleanup(process.pid, taskkill_failure)


class ChainedDocxConverter:
    def __init__(self, primary: Converter, fallback: Converter) -> None:
        self.primary = primary
        self.fallback = fallback

    def convert(self, source: Path, destination: Path) -> str:
        destination.parent.mkdir(parents=True, exist_ok=True)
        failures: list[str] = []
        for name, converter in (
            ("primary", self.primary),
            ("fallback", self.fallback),
        ):
            try:
                temporary_directory = Path(
                    tempfile.mkdtemp(
                        prefix=f".{destination.stem}-{name}-",
                        dir=destination.parent,
                    )
                )
            except Exception as error:
                failures.append(f"{name} temp setup: {type(error).__name__}: {error}")
                continue

            candidate = temporary_directory / destination.name
            published = False
            try:
                if not converter.convert(source, candidate):
                    failures.append(f"{name}: returned False")
                else:
                    with candidate.open("rb") as pdf_file:
                        if pdf_file.read(5) != b"%PDF-":
                            raise ValueError("candidate does not start with %PDF-")
                    with fitz.open(candidate) as document:
                        _ = document.page_count
                    os.replace(candidate, destination)
                    published = True
            except ProcessCleanupError:
                raise
            except Exception as error:
                failures.append(f"{name}: {type(error).__name__}: {error}")
            finally:
                _remove_temporary_directory(temporary_directory)

            if published:
                return name

        reasons = "; ".join(failures)
        raise ConversionError(f"Could not convert {source.name} to PDF: {reasons}")
