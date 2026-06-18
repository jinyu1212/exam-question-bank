from __future__ import annotations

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


class Converter(Protocol):
    def convert(self, source: Path, destination: Path) -> bool: ...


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
        if os.name == "nt":
            try:
                subprocess.run(
                    ["taskkill", "/PID", str(target_pid), "/T", "/F"],
                    capture_output=True,
                    check=False,
                    timeout=30,
                )
            except (OSError, subprocess.TimeoutExpired) as error:
                logger.warning("Failed to taskkill Word process tree: %s", error)

        if process.is_alive():
            process.terminate()
        process.join(5)
        if process.is_alive():
            process.kill()
        process.join(5)
        if process.is_alive():
            raise ConversionError(
                f"Word worker {process.pid} is still alive after kill"
            )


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
        if os.name == "nt":
            try:
                subprocess.run(
                    ["taskkill", "/PID", str(process.pid), "/T", "/F"],
                    capture_output=True,
                    check=False,
                    timeout=30,
                )
            except (OSError, subprocess.TimeoutExpired) as error:
                logger.warning("Failed to taskkill LibreOffice process tree: %s", error)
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
                raise ConversionError(
                    f"LibreOffice process {process.pid} is still alive after kill"
                ) from error
        if process.poll() is None:
            raise ConversionError(
                f"LibreOffice process {process.pid} is still alive after cleanup"
            )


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
