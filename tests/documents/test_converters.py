import queue
import subprocess
import sys
import types
from pathlib import Path

import fitz
import pytest
from filelock import FileLock

from question_bank.documents import converters
from question_bank.documents.converters import (
    ChainedDocxConverter,
    ConversionError,
    LibreOfficeConverter,
    ProcessCleanupError,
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
        if self.action == "cleanup_error":
            raise converters.ProcessCleanupError("process tree still exists")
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


def test_chained_converter_does_not_fallback_after_process_cleanup_failure(
    tmp_path: Path,
) -> None:
    fallback = FakeConverter("pdf")

    with pytest.raises(ConversionError, match="process tree still exists"):
        ChainedDocxConverter(
            FakeConverter("cleanup_error"), fallback
        ).convert(tmp_path / "questions.docx", tmp_path / "questions.pdf")

    assert fallback.calls == []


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


def test_chained_converter_retries_primary_cleanup_and_leaves_no_residue(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    destination = tmp_path / "questions.pdf"
    real_rmtree = converters.shutil.rmtree
    calls = 0

    def flaky_rmtree(path: Path, *args: object, **kwargs: object) -> None:
        nonlocal calls
        calls += 1
        if calls == 1:
            raise PermissionError("candidate is locked")
        real_rmtree(path, *args, **kwargs)

    monkeypatch.setattr(converters.shutil, "rmtree", flaky_rmtree)

    result = ChainedDocxConverter(
        FakeConverter("false"), FakeConverter("pdf")
    ).convert(tmp_path / "questions.docx", destination)

    assert result == "fallback"
    assert destination.exists()
    assert calls == 3
    assert not list(tmp_path.glob(".questions-*-*"))


def test_chained_converter_raises_when_temporary_cleanup_keeps_failing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fallback = FakeConverter("pdf")
    cleanup_paths: list[Path] = []

    def locked_rmtree(path: Path, *args: object, **kwargs: object) -> None:
        cleanup_paths.append(Path(path))
        raise PermissionError("candidate is locked")

    monkeypatch.setattr(converters.shutil, "rmtree", locked_rmtree)

    with pytest.raises(ProcessCleanupError) as error:
        ChainedDocxConverter(FakeConverter("false"), fallback).convert(
            tmp_path / "questions.docx", tmp_path / "questions.pdf"
        )

    assert len(cleanup_paths) == 3
    assert str(cleanup_paths[0]) in str(error.value)
    assert fallback.calls == []


def test_libreoffice_uses_unique_outdir_and_profile_not_shared_stale_pdf(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "input.docx"
    destination = tmp_path / "candidate" / "input.pdf"
    stale = destination.parent / f"{source.stem}.pdf"
    write_pdf(stale)
    command_seen: list[str] = []
    kwargs_seen: dict[str, object] = {}
    closed_streams: list[str] = []
    monkeypatch.setattr(converters.shutil, "which", lambda executable: "soffice.exe")

    class FakeStream:
        def __init__(self, name: str) -> None:
            self.name = name

        def close(self) -> None:
            closed_streams.append(self.name)

    class FakePopen:
        pid = 2468
        returncode = 0
        stdout = FakeStream("stdout")
        stderr = FakeStream("stderr")

        def communicate(self, timeout: float) -> tuple[bytes, bytes]:
            return b"", b""

    def popen(command: list[str], **kwargs: object) -> FakePopen:
        command_seen.extend(command)
        kwargs_seen.update(kwargs)
        return FakePopen()

    monkeypatch.setattr(converters.subprocess, "Popen", popen)

    assert not LibreOfficeConverter().convert(source, destination)
    outdir = Path(command_seen[command_seen.index("--outdir") + 1])
    profile_argument = next(arg for arg in command_seen if arg.startswith("-env:"))
    assert outdir != destination.parent
    assert "UserInstallation=file:" in profile_argument
    assert kwargs_seen == {"stdout": subprocess.PIPE, "stderr": subprocess.PIPE}
    assert closed_streams == ["stdout", "stderr"]
    assert stale.exists()


def test_libreoffice_taskkills_timed_out_process_tree_and_closes_streams(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    events: list[object] = []
    monkeypatch.setattr(converters.shutil, "which", lambda executable: "soffice.exe")

    class FakeStream:
        def close(self) -> None:
            events.append("close")

    class FakePopen:
        pid = 1357
        returncode = None
        stdout = FakeStream()
        stderr = FakeStream()

        def communicate(self, timeout: float) -> tuple[bytes, bytes]:
            events.append(("communicate", timeout))
            raise subprocess.TimeoutExpired("soffice", timeout)

        def poll(self) -> int | None:
            return self.returncode

        def terminate(self) -> None:
            events.append("terminate")

        def kill(self) -> None:
            events.append("kill")

        def wait(self, timeout: float) -> int:
            events.append(("wait", timeout))
            self.returncode = 1
            return 1

    monkeypatch.setattr(converters.subprocess, "Popen", lambda *a, **k: FakePopen())
    def taskkill(command: list[str], **kwargs: object) -> subprocess.CompletedProcess:
        events.append((command, kwargs))
        return subprocess.CompletedProcess(command, 0)

    monkeypatch.setattr(converters.subprocess, "run", taskkill)

    assert not LibreOfficeConverter().convert(
        tmp_path / "input.docx", tmp_path / "candidate" / "input.pdf"
    )
    assert (["taskkill", "/PID", "1357", "/T", "/F"], {"capture_output": True, "check": False, "timeout": 30}) in events
    assert events.count("close") == 2


def test_libreoffice_rejects_failed_taskkill_when_pid_still_exists(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    class FakeStream:
        def close(self) -> None:
            pass

    class FakePopen:
        pid = 2468
        returncode = None
        stdout = FakeStream()
        stderr = FakeStream()

        def communicate(self, timeout: float) -> tuple[bytes, bytes]:
            raise subprocess.TimeoutExpired("soffice", timeout)

        def poll(self) -> int | None:
            return self.returncode

        def terminate(self) -> None:
            self.returncode = 1

        def kill(self) -> None:
            self.returncode = 1

        def wait(self, timeout: float) -> int:
            self.returncode = 1
            return 1

    monkeypatch.setattr(converters.shutil, "which", lambda executable: "soffice.exe")
    monkeypatch.setattr(converters.subprocess, "Popen", lambda *a, **k: FakePopen())
    monkeypatch.setattr(
        converters.subprocess,
        "run",
        lambda command, **kwargs: subprocess.CompletedProcess(command, 1),
    )
    monkeypatch.setattr(converters, "_windows_pid_exists", lambda pid: True, raising=False)

    with pytest.raises(ConversionError, match="taskkill returned 1"):
        LibreOfficeConverter().convert(
            tmp_path / "input.docx", tmp_path / "candidate" / "input.pdf"
        )


def test_libreoffice_returns_false_when_popen_cannot_start(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(converters.shutil, "which", lambda executable: "soffice.exe")

    def popen(*args: object, **kwargs: object) -> None:
        raise OSError("cannot start")

    monkeypatch.setattr(converters.subprocess, "Popen", popen)

    assert not LibreOfficeConverter().convert(
        tmp_path / "input.docx", tmp_path / "candidate" / "input.pdf"
    )


def test_word_converter_terminates_timed_out_process(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    events: list[object] = []

    class FakeQueue:
        def __init__(self) -> None:
            self.values = [4321]

        def get_nowait(self) -> int:
            if not self.values:
                raise queue.Empty
            return self.values.pop(0)

        def close(self) -> None:
            events.append("queue.close")

        def join_thread(self) -> None:
            events.append("queue.join_thread")

    class FakeProcess:
        exitcode = None
        pid = 1234
        alive = True

        def start(self) -> None:
            events.append("start")

        def join(self, timeout: float | None = None) -> None:
            events.append(("join", timeout))

        def is_alive(self) -> bool:
            return self.alive

        def terminate(self) -> None:
            events.append("terminate")
            self.alive = False

        def kill(self) -> None:
            events.append("kill")

        def close(self) -> None:
            events.append("process.close")

    class FakeContext:
        def Queue(self) -> FakeQueue:
            return FakeQueue()

        def Process(self, *, target: object, args: tuple[object, ...]) -> FakeProcess:
            events.append((target, args))
            return FakeProcess()

    original_run = converters.subprocess.run

    def taskkill(command: list[str], **kwargs: object) -> subprocess.CompletedProcess:
        events.append((command, kwargs))
        return subprocess.CompletedProcess(command, 0)

    converters.subprocess.run = taskkill  # type: ignore[assignment]
    pid_states = iter([True] * 101 + [False])
    monkeypatch.setattr(converters, "_windows_pid_exists", lambda pid: next(pid_states))
    monkeypatch.setattr(converters.time, "sleep", lambda seconds: None)
    converter = WordComConverter(timeout=0.25, process_context=FakeContext())
    try:
        result = converter.convert(
            tmp_path / "input.docx", tmp_path / "out" / "output.pdf"
        )
    finally:
        converters.subprocess.run = original_run

    assert not result
    assert "start" in events
    assert "terminate" in events
    assert (["taskkill", "/PID", "4321", "/T", "/F"], {"capture_output": True, "check": False, "timeout": 30}) in events
    assert "process.close" in events
    assert "queue.close" in events


def test_word_converter_rejects_failed_taskkill_when_word_pid_still_exists(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    class FakeQueue:
        def __init__(self) -> None:
            self.values = [4321]

        def get_nowait(self) -> int:
            if not self.values:
                raise queue.Empty
            return self.values.pop(0)

        def close(self) -> None:
            pass

        def join_thread(self) -> None:
            pass

    class FakeProcess:
        exitcode = None
        pid = 1234
        alive = True

        def start(self) -> None:
            pass

        def join(self, timeout: float | None = None) -> None:
            pass

        def is_alive(self) -> bool:
            return self.alive

        def terminate(self) -> None:
            self.alive = False

        def kill(self) -> None:
            self.alive = False

        def close(self) -> None:
            pass

    class FakeContext:
        def Queue(self) -> FakeQueue:
            return FakeQueue()

        def Process(self, **kwargs: object) -> FakeProcess:
            return FakeProcess()

    monkeypatch.setattr(
        converters.subprocess,
        "run",
        lambda command, **kwargs: subprocess.CompletedProcess(command, 1),
    )
    monkeypatch.setattr(converters, "_windows_pid_exists", lambda pid: True, raising=False)
    monkeypatch.setattr(converters.time, "sleep", lambda seconds: None)

    with pytest.raises(ConversionError, match="taskkill returned 1"):
        WordComConverter(timeout=0.01, process_context=FakeContext()).convert(
            tmp_path / "input.docx", tmp_path / "output.pdf"
        )


def test_word_converter_reports_cleanup_failure_when_process_survives_kill(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    events: list[str] = []

    class FakeQueue:
        def get_nowait(self) -> int:
            raise queue.Empty

        def close(self) -> None:
            pass

        def join_thread(self) -> None:
            pass

    class FakeProcess:
        exitcode = None
        pid = 9876

        def start(self) -> None:
            pass

        def join(self, timeout: float | None = None) -> None:
            pass

        def is_alive(self) -> bool:
            return True

        def terminate(self) -> None:
            pass

        def kill(self) -> None:
            pass

        def close(self) -> None:
            events.append("close")

    class FakeContext:
        def Queue(self) -> FakeQueue:
            return FakeQueue()

        def Process(self, **kwargs: object) -> FakeProcess:
            return FakeProcess()

    monkeypatch.setattr(
        converters.subprocess,
        "run",
        lambda command, **kwargs: subprocess.CompletedProcess(command, 0),
    )

    with pytest.raises(ConversionError, match="still alive after kill"):
        WordComConverter(timeout=0.01, process_context=FakeContext()).convert(
            tmp_path / "input.docx", tmp_path / "output.pdf"
        )
    assert events == ["close"]


def test_word_converter_never_kills_unowned_new_word_process(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    events: list[object] = []
    snapshots = iter([{10}])

    class FakeQueue:
        def get_nowait(self) -> int:
            raise queue.Empty

        def close(self) -> None:
            pass

        def join_thread(self) -> None:
            pass

    class FakeProcess:
        exitcode = None
        pid = 9876
        alive = True

        def start(self) -> None:
            pass

        def join(self, timeout: float | None = None) -> None:
            pass

        def is_alive(self) -> bool:
            return self.alive

        def terminate(self) -> None:
            self.alive = False

        def kill(self) -> None:
            self.alive = False

        def close(self) -> None:
            pass

    class FakeContext:
        def Queue(self) -> FakeQueue:
            return FakeQueue()

        def Process(self, **kwargs: object) -> FakeProcess:
            return FakeProcess()

    monkeypatch.setattr(
        converters,
        "_run_windows_taskkill",
        lambda pid, label: events.append((pid, label)),
    )

    with pytest.raises(ProcessCleanupError, match="user.*check Word"):
        WordComConverter(
            timeout=0.01,
            process_context=FakeContext(),
            list_word_pids=lambda: next(snapshots),
            list_worker_word_pids=lambda worker_pid, excluded: set(),
        ).convert(tmp_path / "input.docx", tmp_path / "output.pdf")

    assert events == []


def test_word_converter_kills_only_proven_worker_descendant_word_pid(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    events: list[object] = []
    pid_states = iter([True] * 101 + [False])

    class FakeQueue:
        def get_nowait(self) -> int:
            raise queue.Empty

        def close(self) -> None:
            pass

        def join_thread(self) -> None:
            pass

    class FakeProcess:
        exitcode = None
        pid = 9876
        alive = True

        def start(self) -> None:
            pass

        def join(self, timeout: float | None = None) -> None:
            pass

        def is_alive(self) -> bool:
            return self.alive

        def terminate(self) -> None:
            self.alive = False

        def kill(self) -> None:
            self.alive = False

        def close(self) -> None:
            pass

    class FakeContext:
        def Queue(self) -> FakeQueue:
            return FakeQueue()

        def Process(self, **kwargs: object) -> FakeProcess:
            return FakeProcess()

    monkeypatch.setattr(converters, "_windows_pid_exists", lambda pid: next(pid_states))
    monkeypatch.setattr(converters.time, "sleep", lambda seconds: None)
    monkeypatch.setattr(
        converters,
        "_run_windows_taskkill",
        lambda pid, label: events.append((pid, label)),
    )

    result = WordComConverter(
        timeout=0.01,
        process_context=FakeContext(),
        list_word_pids=lambda: {10},
        list_worker_word_pids=lambda worker_pid, excluded: {10, 20},
    ).convert(tmp_path / "input.docx", tmp_path / "output.pdf")

    assert result is False
    assert events == [(20, "Word cleanup")]


def test_word_descendant_filter_excludes_preexisting_and_unrelated_word(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    class FakeProcess:
        def __init__(self, pid: int, name: str, ancestors: list[int]) -> None:
            self.info = {"pid": pid, "name": name}
            self._ancestors = ancestors

        def parents(self) -> list[object]:
            return [types.SimpleNamespace(pid=pid) for pid in self._ancestors]

    processes = [
        FakeProcess(10, "WINWORD.EXE", [9876]),
        FakeProcess(20, "WINWORD.EXE", [9876, 100]),
        FakeProcess(30, "WINWORD.EXE", [200]),
        FakeProcess(40, "notepad.exe", [9876]),
    ]
    monkeypatch.setattr(
        converters.psutil, "process_iter", lambda attrs: processes, raising=False
    )

    assert converters._list_worker_descendant_word_pids(9876, {10}) == {20}


def test_resolve_word_pid_rejects_concurrent_user_word_when_hwnd_unavailable(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    class FakeWord:
        @property
        def Hwnd(self) -> int:
            raise AttributeError("Hwnd unavailable")

    monkeypatch.setattr(converters, "_word_process_ids", lambda: {10, 20})
    monkeypatch.setattr(
        converters,
        "_list_worker_descendant_word_pids",
        lambda worker_pid, excluded: set(),
    )

    with pytest.raises(ProcessCleanupError, match="proven.*worker descendant"):
        converters._resolve_word_pid(FakeWord(), {10})


def test_resolve_word_pid_accepts_only_proven_worker_descendant_without_hwnd(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    class FakeWord:
        @property
        def Hwnd(self) -> int:
            raise AttributeError("Hwnd unavailable")

    monkeypatch.setattr(
        converters,
        "_word_process_ids",
        lambda: pytest.fail("PID difference fallback must not be used"),
    )
    monkeypatch.setattr(
        converters,
        "_list_worker_descendant_word_pids",
        lambda worker_pid, excluded: {30},
    )

    assert converters._resolve_word_pid(FakeWord(), {10}) == 30


def test_resolve_word_pid_uses_open_document_window_handle(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    class FakeWord:
        @property
        def Hwnd(self) -> int:
            raise AttributeError("Hwnd unavailable")

    class FakeWindow:
        Hwnd = 999

    class FakeDocument:
        ActiveWindow = FakeWindow()

    monkeypatch.setattr(
        converters,
        "_list_worker_descendant_word_pids",
        lambda worker_pid, excluded: pytest.fail(
            "ancestor fallback must not run when document Hwnd is available"
        ),
    )
    win32process_module = types.ModuleType("win32process")
    win32process_module.GetWindowThreadProcessId = lambda hwnd: (11, 2222)  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "win32process", win32process_module)

    assert converters._resolve_word_pid(FakeWord(), {10}, FakeDocument()) == 2222


def test_word_converter_lock_timeout_does_not_start_worker(tmp_path: Path) -> None:
    lock_path = tmp_path / "shared-word.lock"
    events: list[str] = []

    class FakeContext:
        def Queue(self) -> object:
            events.append("queue")
            return object()

        def Process(self, **kwargs: object) -> object:
            events.append("process")
            return object()

    with FileLock(lock_path):
        with pytest.raises(ConversionError, match="Word conversion lock timeout"):
            WordComConverter(
                lock_path=lock_path,
                lock_timeout=0.01,
                process_context=FakeContext(),
            ).convert(tmp_path / "input.docx", tmp_path / "output.pdf")

    assert events == []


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

    class FakeQueue:
        def put(self, value: object) -> None:
            events.append(value)

    class FakeWord:
        Visible = True
        DisplayAlerts = 1
        Hwnd = 999
        Documents = FakeDocuments()

        def Quit(self) -> None:
            events.append("quit")

    pythoncom_module = types.ModuleType("pythoncom")
    pythoncom_module.CoInitialize = lambda: events.append("initialize")  # type: ignore[attr-defined]
    pythoncom_module.CoUninitialize = lambda: events.append("uninitialize")  # type: ignore[attr-defined]
    client_module = types.ModuleType("win32com.client")
    client_module.DispatchEx = lambda name: FakeWord()  # type: ignore[attr-defined]
    win32process_module = types.ModuleType("win32process")
    win32process_module.GetWindowThreadProcessId = lambda hwnd: (11, 2222)  # type: ignore[attr-defined]
    win32com_module = types.ModuleType("win32com")
    win32com_module.client = client_module  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "pythoncom", pythoncom_module)
    monkeypatch.setitem(sys.modules, "win32process", win32process_module)
    monkeypatch.setitem(sys.modules, "win32com", win32com_module)
    monkeypatch.setitem(sys.modules, "win32com.client", client_module)
    monkeypatch.setattr(converters, "_word_process_ids", lambda: set())

    _word_com_worker(str(source), str(destination), FakeQueue())

    assert events == [
        "initialize",
        ("open", str(source.resolve()), True),
        ("pid", 2222),
        ("export", str(destination.resolve()), 17),
        ("close", False),
        "quit",
        ("cleanup", None),
        "uninitialize",
    ]


def test_word_worker_reports_cleanup_failure_instead_of_swallowing_it(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    events: list[object] = []

    class FakeDocument:
        def ExportAsFixedFormat(self, path: str, format_code: int) -> None:
            write_pdf(Path(path))

        def Close(self, save_changes: bool) -> None:
            raise RuntimeError("close failed")

    class FakeDocuments:
        def Open(self, path: str, ReadOnly: bool) -> FakeDocument:
            return FakeDocument()

    class FakeWord:
        Hwnd = 999
        Visible = True
        DisplayAlerts = 1
        Documents = FakeDocuments()

        def Quit(self) -> None:
            events.append("quit")

    class FakeQueue:
        def put(self, value: object) -> None:
            events.append(value)

    pythoncom_module = types.ModuleType("pythoncom")
    pythoncom_module.CoInitialize = lambda: None  # type: ignore[attr-defined]
    pythoncom_module.CoUninitialize = lambda: None  # type: ignore[attr-defined]
    client_module = types.ModuleType("win32com.client")
    client_module.DispatchEx = lambda name: FakeWord()  # type: ignore[attr-defined]
    win32process_module = types.ModuleType("win32process")
    win32process_module.GetWindowThreadProcessId = lambda hwnd: (11, 2222)  # type: ignore[attr-defined]
    win32com_module = types.ModuleType("win32com")
    win32com_module.client = client_module  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "pythoncom", pythoncom_module)
    monkeypatch.setitem(sys.modules, "win32process", win32process_module)
    monkeypatch.setitem(sys.modules, "win32com", win32com_module)
    monkeypatch.setitem(sys.modules, "win32com.client", client_module)
    monkeypatch.setattr(converters, "_word_process_ids", lambda: set())

    with pytest.raises(ProcessCleanupError, match="close failed"):
        _word_com_worker(
            str(tmp_path / "input.docx"),
            str(tmp_path / "output.pdf"),
            FakeQueue(),
        )

    assert ("pid", 2222) in events
    assert any(
        isinstance(event, tuple)
        and event[0] == "cleanup"
        and "close failed" in str(event[1])
        for event in events
    )
    assert "quit" in events


def test_word_converter_rejects_worker_cleanup_failure_after_conversion(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    class FakeQueue:
        def __init__(self) -> None:
            self.values = [("pid", 4321), ("cleanup", "Word close failed")]

        def get_nowait(self) -> object:
            if not self.values:
                raise queue.Empty
            return self.values.pop(0)

        def close(self) -> None:
            pass

        def join_thread(self) -> None:
            pass

    class FakeProcess:
        exitcode = 0
        pid = 1234

        def start(self) -> None:
            pass

        def join(self, timeout: float | None = None) -> None:
            pass

        def is_alive(self) -> bool:
            return False

        def close(self) -> None:
            pass

    class FakeContext:
        def Queue(self) -> FakeQueue:
            return FakeQueue()

        def Process(self, **kwargs: object) -> FakeProcess:
            return FakeProcess()

    monkeypatch.setattr(converters, "_windows_pid_exists", lambda pid: False)

    with pytest.raises(ProcessCleanupError, match="Word close failed"):
        WordComConverter(process_context=FakeContext()).convert(
            tmp_path / "input.docx", tmp_path / "output.pdf"
        )


@pytest.mark.parametrize(
    ("taskkill_failure", "expected_error"),
    [
        (None, "required forced cleanup"),
        ("Word cleanup taskkill returned 1 for PID 4321", "taskkill returned 1"),
    ],
)
def test_word_converter_force_cleans_reported_word_pid_and_rejects_success(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    taskkill_failure: str | None,
    expected_error: str,
) -> None:
    events: list[object] = []
    pid_states = iter(
        [True] * (112 if taskkill_failure is not None else 101)
        + ([] if taskkill_failure is not None else [False])
    )

    class FakeQueue:
        def __init__(self) -> None:
            self.values = [("pid", 4321), ("cleanup", None)]

        def get_nowait(self) -> object:
            if not self.values:
                raise queue.Empty
            return self.values.pop(0)

        def close(self) -> None:
            pass

        def join_thread(self) -> None:
            pass

    class FakeProcess:
        exitcode = 0
        pid = 1234

        def start(self) -> None:
            pass

        def join(self, timeout: float | None = None) -> None:
            pass

        def is_alive(self) -> bool:
            return False

        def close(self) -> None:
            pass

    class FakeContext:
        def Queue(self) -> FakeQueue:
            return FakeQueue()

        def Process(self, **kwargs: object) -> FakeProcess:
            return FakeProcess()

    monkeypatch.setattr(converters, "_windows_pid_exists", lambda pid: next(pid_states))
    monkeypatch.setattr(converters.time, "sleep", lambda seconds: None)
    monkeypatch.setattr(
        converters,
        "_run_windows_taskkill",
        lambda pid, label: events.append((pid, label)) or taskkill_failure,
    )
    destination = tmp_path / "output.pdf"
    write_pdf(destination)

    with pytest.raises(ProcessCleanupError, match=expected_error):
        WordComConverter(process_context=FakeContext()).convert(
            tmp_path / "input.docx", destination
        )

    assert events == [(4321, "Word cleanup")]
