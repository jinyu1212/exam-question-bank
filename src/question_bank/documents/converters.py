from __future__ import annotations

import multiprocessing
import os
import shutil
import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, Protocol

import fitz


class ConversionError(RuntimeError):
    """Raised when no configured converter can create a valid PDF."""


class Converter(Protocol):
    def convert(self, source: Path, destination: Path) -> bool: ...


def _word_com_worker(source: str, destination: str) -> None:
    import pythoncom

    pythoncom.CoInitialize()
    word = None
    document = None
    try:
        import win32com.client

        destination_path = Path(destination)
        destination_path.parent.mkdir(parents=True, exist_ok=True)
        word = win32com.client.DispatchEx("Word.Application")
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
        try:
            process = self.process_context.Process(
                target=_word_com_worker,
                args=(str(source), str(destination)),
            )
            process.start()
            process.join(self.timeout)
            if process.is_alive():
                process.terminate()
                process.join(5)
                if process.is_alive() and hasattr(process, "kill"):
                    process.kill()
                    process.join(5)
                return False
            return process.exitcode == 0 and destination.exists()
        except Exception:
            return False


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
                result = subprocess.run(
                    command,
                    capture_output=True,
                    timeout=120,
                    check=False,
                )
            except (subprocess.TimeoutExpired, OSError):
                return False

            produced = output_directory / f"{source.stem}.pdf"
            if result.returncode != 0 or not produced.exists():
                return False
            os.replace(produced, destination)
            return True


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
            with TemporaryDirectory(
                prefix=f".{destination.stem}-{name}-", dir=destination.parent
            ) as temporary_directory:
                candidate = Path(temporary_directory) / destination.name
                try:
                    if not converter.convert(source, candidate):
                        failures.append(f"{name}: returned False")
                        continue
                    with candidate.open("rb") as pdf_file:
                        if pdf_file.read(5) != b"%PDF-":
                            raise ValueError("candidate does not start with %PDF-")
                    with fitz.open(candidate) as document:
                        _ = document.page_count
                    os.replace(candidate, destination)
                    return name
                except Exception as error:
                    failures.append(f"{name}: {type(error).__name__}: {error}")

        reasons = "; ".join(failures)
        raise ConversionError(f"Could not convert {source.name} to PDF: {reasons}")
