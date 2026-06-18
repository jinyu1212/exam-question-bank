import subprocess
import sys
import types
from pathlib import Path

import fitz
import pytest

from question_bank.documents import converters
from question_bank.documents.converters import (
    ChainedDocxConverter,
    ConversionError,
    LibreOfficeConverter,
    WordComConverter,
    _word_com_worker,
)


def write_pdf(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    document = fitz.open()
    document.new_page()
    document.save(path)
    document.close()


class FakeConverter:
    def __init__(self, action: str) -> None:
        self.action = action
        self.calls: list[tuple[Path, Path]] = []

    def convert(self, source: Path, destination: Path) -> bool:
        self.calls.append((source, destination))
        if self.action == "pdf":
            write_pdf(destination)
            return True
        if self.action == "truncated":
            destination.write_bytes(b"%PDF-1.7\n")
            return True
        if self.action == "prefixed_pdf":
            write_pdf(destination)
            destination.write_bytes(b"JUNK\n" + destination.read_bytes())
            return True
        if self.action == "raise":
            raise RuntimeError("converter crashed")
        return False


def test_chained_converter_rejects_truncated_pdf_and_uses_fallback(
    tmp_path: Path,
) -> None:
    source = tmp_path / "questions.docx"
    destination = tmp_path / "questions.pdf"
    primary = FakeConverter("truncated")
    fallback = FakeConverter("pdf")

    result = ChainedDocxConverter(primary, fallback).convert(source, destination)

    assert result == "fallback"
    with fitz.open(destination) as document:
        assert document.page_count == 1
    assert primary.calls[0][1] != destination
    assert fallback.calls[0][1] != destination


def test_chained_converter_rejects_structurally_valid_pdf_with_wrong_header(
    tmp_path: Path,
) -> None:
    source = tmp_path / "questions.docx"
    destination = tmp_path / "questions.pdf"

    result = ChainedDocxConverter(
        FakeConverter("prefixed_pdf"), FakeConverter("pdf")
    ).convert(source, destination)

    assert result == "fallback"
    assert destination.read_bytes()[:5] == b"%PDF-"


def test_chained_converter_continues_after_adapter_exception(tmp_path: Path) -> None:
    source = tmp_path / "questions.docx"
    destination = tmp_path / "questions.pdf"

    result = ChainedDocxConverter(
        FakeConverter("raise"), FakeConverter("pdf")
    ).convert(source, destination)

    assert result == "fallback"
    with fitz.open(destination) as document:
        assert document.page_count == 1


def test_chained_converter_preserves_existing_destination_and_cleans_temps(
    tmp_path: Path,
) -> None:
    source = tmp_path / "unconvertible.docx"
    destination = tmp_path / "existing.pdf"
    original = b"existing destination"
    destination.write_bytes(original)
    before = set(tmp_path.iterdir())

    with pytest.raises(ConversionError) as error:
        ChainedDocxConverter(
            FakeConverter("false"), FakeConverter("raise")
        ).convert(source, destination)

    assert source.name in str(error.value)
    assert "primary: returned False" in str(error.value)
    assert "fallback: RuntimeError: converter crashed" in str(error.value)
    assert destination.read_bytes() == original
    assert set(tmp_path.iterdir()) == before


def test_libreoffice_uses_unique_outdir_and_profile_not_shared_stale_pdf(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "input.docx"
    destination = tmp_path / "candidate" / "input.pdf"
    stale = destination.parent / f"{source.stem}.pdf"
    write_pdf(stale)
    command_seen: list[str] = []
    kwargs_seen: dict[str, object] = {}
    monkeypatch.setattr(converters.shutil, "which", lambda executable: "soffice.exe")

    def run(command: list[str], **kwargs: object) -> types.SimpleNamespace:
        command_seen.extend(command)
        kwargs_seen.update(kwargs)
        return types.SimpleNamespace(returncode=0)

    monkeypatch.setattr(converters.subprocess, "run", run)

    assert not LibreOfficeConverter().convert(source, destination)
    outdir = Path(command_seen[command_seen.index("--outdir") + 1])
    profile_argument = next(arg for arg in command_seen if arg.startswith("-env:"))
    assert outdir != destination.parent
    assert "UserInstallation=file:" in profile_argument
    assert "text" not in kwargs_seen
    assert kwargs_seen["capture_output"] is True
    assert stale.exists()


@pytest.mark.parametrize(
    "failure",
    [subprocess.TimeoutExpired("soffice", 120), OSError("cannot start")],
)
def test_libreoffice_returns_false_for_process_failures(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    failure: Exception,
) -> None:
    monkeypatch.setattr(converters.shutil, "which", lambda executable: "soffice.exe")

    def run(*args: object, **kwargs: object) -> None:
        raise failure

    monkeypatch.setattr(converters.subprocess, "run", run)

    assert not LibreOfficeConverter().convert(
        tmp_path / "input.docx", tmp_path / "candidate" / "input.pdf"
    )


def test_word_converter_terminates_timed_out_process(tmp_path: Path) -> None:
    events: list[object] = []

    class FakeProcess:
        exitcode = None

        def start(self) -> None:
            events.append("start")

        def join(self, timeout: float | None = None) -> None:
            events.append(("join", timeout))

        def is_alive(self) -> bool:
            return True

        def terminate(self) -> None:
            events.append("terminate")

        def kill(self) -> None:
            events.append("kill")

    class FakeContext:
        def Process(self, *, target: object, args: tuple[str, str]) -> FakeProcess:
            events.append((target, args))
            return FakeProcess()

    converter = WordComConverter(timeout=0.25, process_context=FakeContext())
    result = converter.convert(tmp_path / "input.docx", tmp_path / "out" / "output.pdf")

    assert not result
    assert "start" in events
    assert ("join", 0.25) in events
    assert "terminate" in events
    assert "kill" in events


def test_word_worker_initializes_com_and_always_cleans_up(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "input.docx"
    destination = tmp_path / "output.pdf"
    events: list[object] = []

    class FakeDocument:
        def ExportAsFixedFormat(self, path: str, format_code: int) -> None:
            events.append(("export", path, format_code))
            write_pdf(Path(path))

        def Close(self, save_changes: bool) -> None:
            events.append(("close", save_changes))

    class FakeDocuments:
        def Open(self, path: str, ReadOnly: bool) -> FakeDocument:
            events.append(("open", path, ReadOnly))
            return FakeDocument()

    class FakeWord:
        Visible = True
        DisplayAlerts = 1
        Documents = FakeDocuments()

        def Quit(self) -> None:
            events.append("quit")

    pythoncom_module = types.ModuleType("pythoncom")
    pythoncom_module.CoInitialize = lambda: events.append("initialize")  # type: ignore[attr-defined]
    pythoncom_module.CoUninitialize = lambda: events.append("uninitialize")  # type: ignore[attr-defined]
    client_module = types.ModuleType("win32com.client")
    client_module.DispatchEx = lambda name: FakeWord()  # type: ignore[attr-defined]
    win32com_module = types.ModuleType("win32com")
    win32com_module.client = client_module  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "pythoncom", pythoncom_module)
    monkeypatch.setitem(sys.modules, "win32com", win32com_module)
    monkeypatch.setitem(sys.modules, "win32com.client", client_module)

    _word_com_worker(str(source), str(destination))

    assert events == [
        "initialize",
        ("open", str(source.resolve()), True),
        ("export", str(destination.resolve()), 17),
        ("close", False),
        "quit",
        "uninitialize",
    ]
