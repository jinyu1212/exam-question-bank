from __future__ import annotations

from pathlib import Path
from threading import Event

from PySide6.QtCore import QThreadPool, QTimer

from question_bank.services.import_job import ImportJobResult
from question_bank.ui.main_window import MainWindow


class ImmediateService:
    def __init__(self, result: ImportJobResult | None = None, error: Exception | None = None):
        self.result = result or ImportJobResult(7, 12, False)
        self.error = error

    def run(self, source, role):
        if self.error is not None:
            raise self.error
        return self.result


def make_window(qtbot, service):
    pool = QThreadPool()
    pool.setMaxThreadCount(4)
    window = MainWindow(service, pool)
    qtbot.addWidget(window)
    return window, pool


def test_import_success_adds_result_row(qtbot, tmp_path, monkeypatch):
    window, pool = make_window(qtbot, ImmediateService())
    source = tmp_path / "试卷.pdf"
    source.touch()
    monkeypatch.setattr(window, "choose_files", lambda: [source])

    window.start_selected_import()

    qtbot.waitUntil(lambda: window.status_label.text() == "完成：12 道题")
    assert window.results_table.rowCount() == 1
    assert window.results_table.item(0, 0).text() == "7"
    assert window.results_table.item(0, 1).text() == "12"
    pool.waitForDone()


def test_import_failure_is_displayed(qtbot, tmp_path, monkeypatch):
    window, pool = make_window(qtbot, ImmediateService(error=RuntimeError("解析失败")))
    source = tmp_path / "broken.pdf"
    source.touch()
    monkeypatch.setattr(window, "choose_files", lambda: [source])

    window.start_selected_import()

    qtbot.waitUntil(lambda: window.status_label.text() == "失败：解析失败")
    assert window.results_table.rowCount() == 0
    pool.waitForDone()


def test_finished_workers_are_released(qtbot, tmp_path, monkeypatch):
    window, pool = make_window(qtbot, ImmediateService())
    source = tmp_path / "paper.pdf"
    source.touch()
    monkeypatch.setattr(window, "choose_files", lambda: [source])

    window.start_selected_import()

    qtbot.waitUntil(lambda: not window._active_workers)
    pool.waitForDone()


def test_multiple_files_each_add_a_result(qtbot, tmp_path, monkeypatch):
    class SequencedService:
        def __init__(self):
            self.document_ids = iter((21, 22))

        def run(self, source, role):
            return ImportJobResult(next(self.document_ids), 3, False)

    window, pool = make_window(qtbot, SequencedService())
    sources = [tmp_path / "one.pdf", tmp_path / "two.docx"]
    monkeypatch.setattr(window, "choose_files", lambda: sources)

    window.start_selected_import()

    qtbot.waitUntil(lambda: window.results_table.rowCount() == 2)
    assert {window.results_table.item(row, 0).text() for row in range(2)} == {"21", "22"}
    pool.waitForDone()


def test_ui_remains_responsive_while_import_is_blocked(qtbot, tmp_path, monkeypatch):
    started = Event()
    release = Event()

    class BlockingService:
        def run(self, source, role):
            started.set()
            release.wait(timeout=5)
            return ImportJobResult(9, 1, False)

    window, pool = make_window(qtbot, BlockingService())
    monkeypatch.setattr(window, "choose_files", lambda: [tmp_path / "slow.pdf"])
    timer_fired = []

    window.start_selected_import()
    QTimer.singleShot(0, lambda: timer_fired.append(True))

    qtbot.waitUntil(started.is_set)
    qtbot.waitUntil(lambda: bool(timer_fired))
    release.set()
    qtbot.waitUntil(lambda: window.results_table.rowCount() == 1)
    pool.waitForDone()
