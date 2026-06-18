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
from typing import Any, Protocol

import fitz


logger = logging.getLogger(__name__)


class ConversionError(RuntimeError):
    """Raised when no configured converter can create a valid PDF."""


class ProcessCleanupError(ConversionError):
    """Raised when a converter process cannot be confirmed as stopped."""


class Converter(Protocol):
    def convert(self, source: Path, destination: Path) -> bool: ...


def _windows_pid_exists(pid: int) -> bool | None:
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        open_process = kernel32.OpenProcess
        open_process.argtypes = [ctypes.c_uint32, ctypes.c_int, ctypes.c_uint32]
        open_process.restype = ctypes.c_void_p
        close_handle = kernel32.CloseHandle
        close_handle.argtypes = [ctypes.c_void_p]
        close_handle.restype = ctypes.c_int
        handle = open_process(0x1000, False, pid)
        if handle:
            close_handle(handle)
            return True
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


def _word_com_worker(source: str, destination: str, pid_queue: Any) -> None:
    import pythoncom
    import win32process

    pythoncom.CoInitialize()
    word = None
    document = None
    try:
        import win32com.client

        destination_path = Path(destination)
        destination_path.parent.mkdir(parents=True, exist_ok=True)
        word = win32com.client.DispatchEx("Word.Application")
        _, word_pid = win32process.GetWindowThreadProcessId(word.Hwnd)
        pid_queue.put(word_pid)
        word.Visible = False
        word.DisplayAlerts = 0
        document = word.Documents.Open(str(Path(source).resolve()), ReadOnly=True)
        document.ExportAsFixedFormat(str(destination_path.resolve()), 17)
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


class WordComConverter:
    def __init__(self, timeout: float = 120, process_context: Any = None) -> None:
        self.timeout = timeout
        self.process_context = process_context or multiprocessing.get_context("spawn")

    def convert(self, source: Path, destination: Path) -> bool:
        destination.parent.mkdir(parents=True, exist_ok=True)
        pid_queue = self.process_context.Queue()
        process = None
        try:
            process = self.process_context.Process(
                target=_word_com_worker,
                args=(str(source), str(destination), pid_queue),
            )
            process.start()
            word_pid = None
            deadline = time.monotonic() + self.timeout
            while process.is_alive():
                word_pid = self._read_word_pid(pid_queue, word_pid)
                remaining = deadline - time.monotonic()
                if remaining <= 0:
                    break
                process.join(min(0.1, remaining))
            word_pid = self._read_word_pid(pid_queue, word_pid)
            if process.is_alive():
                self._stop_timed_out_process(process, word_pid)
                return False
            return process.exitcode == 0 and destination.exists()
        except ConversionError:
            raise
        except Exception:
            return False
        finally:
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

    @staticmethod
    def _read_word_pid(pid_queue: Any, current: int | None) -> int | None:
        try:
            while True:
                current = pid_queue.get_nowait()
        except queue.Empty:
            return current

    @staticmethod
    def _stop_timed_out_process(process: Any, word_pid: int | None) -> None:
        target_pid = word_pid or process.pid
        taskkill_failure = None
        if os.name == "nt":
            taskkill_failure = _run_windows_taskkill(target_pid, "Word cleanup")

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
        _confirm_taskkill_cleanup(target_pid, taskkill_failure)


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
                try:
                    shutil.rmtree(temporary_directory)
                except Exception as error:
                    reason = f"{name} cleanup: {type(error).__name__}: {error}"
                    failures.append(reason)
                    logger.warning(reason)

            if published:
                return name

        reasons = "; ".join(failures)
        raise ConversionError(f"Could not convert {source.name} to PDF: {reasons}")
