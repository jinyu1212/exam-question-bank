from __future__ import annotations

import shutil
import subprocess
from pathlib import Path
from typing import Protocol


class ConversionError(RuntimeError):
    """Raised when no configured converter can create a valid PDF."""


class Converter(Protocol):
    def convert(self, source: Path, destination: Path) -> bool: ...


class WordComConverter:
    def convert(self, source: Path, destination: Path) -> bool:
        word = None
        document = None
        try:
            import win32com.client

            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            document = word.Documents.Open(str(source.resolve()), ReadOnly=True)
            document.ExportAsFixedFormat(str(destination.resolve()), 17)
            return destination.exists()
        except Exception:
            return False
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


class LibreOfficeConverter:
    def __init__(self, executable: str = "soffice") -> None:
        self.executable = executable

    def convert(self, source: Path, destination: Path) -> bool:
        executable = shutil.which(self.executable)
        if executable is None:
            return False

        destination.parent.mkdir(parents=True, exist_ok=True)
        result = subprocess.run(
            [
                executable,
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(destination.parent),
                str(source),
            ],
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )
        produced = destination.parent / f"{source.stem}.pdf"
        if result.returncode != 0 or not produced.exists():
            return False
        if produced != destination:
            produced.replace(destination)
        return True


class ChainedDocxConverter:
    def __init__(self, primary: Converter, fallback: Converter) -> None:
        self.primary = primary
        self.fallback = fallback

    def convert(self, source: Path, destination: Path) -> str:
        for name, converter in (
            ("primary", self.primary),
            ("fallback", self.fallback),
        ):
            destination.unlink(missing_ok=True)
            if converter.convert(source, destination) and self._is_pdf(destination):
                return name
        raise ConversionError(f"Could not convert {source.name} to PDF")

    @staticmethod
    def _is_pdf(destination: Path) -> bool:
        try:
            with destination.open("rb") as pdf:
                return pdf.read(5) == b"%PDF-"
        except OSError:
            return False
