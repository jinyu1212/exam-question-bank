import sys
import types
from pathlib import Path

import pytest

from question_bank.documents import converters
from question_bank.documents.converters import (
    ChainedDocxConverter,
    ConversionError,
    LibreOfficeConverter,
    WordComConverter,
)


class FakeConverter:
    def __init__(self, succeeds: bool) -> None:
        self.succeeds = succeeds
        self.calls: list[tuple[Path, Path]] = []

    def convert(self, source: Path, destination: Path) -> bool:
        self.calls.append((source, destination))
        if self.succeeds:
            destination.write_bytes(b"%PDF-1.7\n")
        return self.succeeds


def test_chained_converter_uses_fallback_after_primary_failure(tmp_path: Path) -> None:
    source = tmp_path / "questions.docx"
    destination = tmp_path / "questions.pdf"
    source.write_bytes(b"docx")
    primary = FakeConverter(succeeds=False)
    fallback = FakeConverter(succeeds=True)

    result = ChainedDocxConverter(primary, fallback).convert(source, destination)

    assert result == "fallback"
    assert primary.calls == [(source, destination)]
    assert fallback.calls == [(source, destination)]
    assert destination.read_bytes().startswith(b"%PDF-")


def test_chained_converter_rejects_non_pdf_output(tmp_path: Path) -> None:
    source = tmp_path / "questions.docx"
    destination = tmp_path / "questions.pdf"
    primary = FakeConverter(succeeds=True)
    fallback = FakeConverter(succeeds=True)

    def write_invalid_pdf(source: Path, destination: Path) -> bool:
        primary.calls.append((source, destination))
        destination.write_bytes(b"not a PDF")
        return True

    primary.convert = write_invalid_pdf  # type: ignore[method-assign]

    result = ChainedDocxConverter(primary, fallback).convert(source, destination)

    assert result == "fallback"
    assert destination.read_bytes().startswith(b"%PDF-")


def test_chained_converter_raises_when_both_converters_fail(tmp_path: Path) -> None:
    source = tmp_path / "unconvertible.docx"
    destination = tmp_path / "unconvertible.pdf"

    with pytest.raises(ConversionError, match="unconvertible.docx"):
        ChainedDocxConverter(
            FakeConverter(succeeds=False), FakeConverter(succeeds=False)
        ).convert(source, destination)


def test_libreoffice_converter_returns_false_when_executable_is_missing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(converters.shutil, "which", lambda executable: None)

    assert not LibreOfficeConverter().convert(
        tmp_path / "questions.docx", tmp_path / "questions.pdf"
    )


def test_libreoffice_converter_moves_generated_pdf_to_destination(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "input.docx"
    destination = tmp_path / "output" / "renamed.pdf"
    calls: list[tuple[list[str], dict[str, object]]] = []
    monkeypatch.setattr(converters.shutil, "which", lambda executable: "soffice.exe")

    def run(command: list[str], **kwargs: object) -> types.SimpleNamespace:
        calls.append((command, kwargs))
        (destination.parent / "input.pdf").write_bytes(b"%PDF-1.7\n")
        return types.SimpleNamespace(returncode=0)

    monkeypatch.setattr(converters.subprocess, "run", run)

    assert LibreOfficeConverter().convert(source, destination)
    assert destination.read_bytes().startswith(b"%PDF-")
    assert calls == [
        (
            [
                "soffice.exe",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(destination.parent),
                str(source),
            ],
            {
                "capture_output": True,
                "text": True,
                "timeout": 120,
                "check": False,
            },
        )
    ]


def test_word_converter_exports_pdf_and_closes_word(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "input.docx"
    destination = tmp_path / "output.pdf"
    events: list[object] = []

    class FakeDocument:
        def ExportAsFixedFormat(self, path: str, format_code: int) -> None:
            events.append(("export", path, format_code))
            Path(path).write_bytes(b"%PDF-1.7\n")

        def Close(self, save_changes: bool) -> None:
            events.append(("close", save_changes))

    class FakeDocuments:
        def Open(self, path: str, ReadOnly: bool) -> FakeDocument:
            events.append(("open", path, ReadOnly))
            return FakeDocument()

    class FakeWord:
        def __init__(self) -> None:
            self.Visible = True
            self.DisplayAlerts = 1
            self.Documents = FakeDocuments()

        def Quit(self) -> None:
            events.append("quit")

    word = FakeWord()
    client_module = types.ModuleType("win32com.client")
    client_module.DispatchEx = lambda name: word  # type: ignore[attr-defined]
    win32com_module = types.ModuleType("win32com")
    win32com_module.client = client_module  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "win32com", win32com_module)
    monkeypatch.setitem(sys.modules, "win32com.client", client_module)

    assert WordComConverter().convert(source, destination)
    assert word.Visible is False
    assert word.DisplayAlerts == 0
    assert events == [
        ("open", str(source.resolve()), True),
        ("export", str(destination.resolve()), 17),
        ("close", False),
        "quit",
    ]
