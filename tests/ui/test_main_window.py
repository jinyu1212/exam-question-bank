from __future__ import annotations

from pathlib import Path
from threading import Event

from PySide6.QtCore import QThreadPool, QTimer
from PySide6.QtGui import QCloseEvent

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
    assert window.results_table.item(0, 0).text() == "试卷.pdf"
    assert window.results_table.item(0, 1).text() == "成功"
    assert window.results_table.item(0, 2).text() == "7"
    assert window.results_table.item(0, 3).text() == "12"
    pool.waitForDone()


def test_import_failure_is_displayed(qtbot, tmp_path, monkeypatch):
    window, pool = make_window(qtbot, ImmediateService(error=RuntimeError("解析失败")))
    source = tmp_path / "broken.pdf"
    source.touch()
    monkeypatch.setattr(window, "choose_files", lambda: [source])

    window.start_selected_import()

    qtbot.waitUntil(lambda: window.status_label.text() == "失败：解析失败")
    assert window.results_table.rowCount() == 1
    assert window.results_table.item(0, 1).text() == "失败：解析失败"
    pool.waitForDone()


def test_finished_workers_are_released(qtbot, tmp_path, monkeypatch):
    window, pool = make_window(qtbot, ImmediateService())
    source = tmp_path / "paper.pdf"
    source.touch()
    monkeypatch.setattr(window, "choose_files", lambda: [source])

    window.start_selected_import()

    qtbot.waitUntil(lambda: not window._workers_by_task_id)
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
    qtbot.waitUntil(lambda: not window._workers_by_task_id)
    assert {window.results_table.item(row, 2).text() for row in range(2)} == {"21", "22"}
    assert window.status_label.text() == "进行中 0，成功 2，失败 0"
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


def test_out_of_order_results_update_their_own_rows(qtbot, tmp_path, monkeypatch):
    started = {"slow.pdf": Event(), "bad.docx": Event()}
    release = {"slow.pdf": Event(), "bad.docx": Event()}

    class OutOfOrderService:
        def run(self, source, role):
            started[source.name].set()
            release[source.name].wait(timeout=5)
            if source.name == "bad.docx":
                raise RuntimeError("转换失败")
            return ImportJobResult(31, 8, False)

    window, pool = make_window(qtbot, OutOfOrderService())
    sources = [tmp_path / "slow.pdf", tmp_path / "bad.docx"]
    monkeypatch.setattr(window, "choose_files", lambda: sources)

    window.start_selected_import()

    qtbot.waitUntil(lambda: all(event.is_set() for event in started.values()))
    assert window.results_table.rowCount() == 2
    assert [window.results_table.item(row, 0).text() for row in range(2)] == [
        "slow.pdf",
        "bad.docx",
    ]
    assert window.status_label.text() == "进行中 2，成功 0，失败 0"

    release["bad.docx"].set()
    qtbot.waitUntil(lambda: window.results_table.item(1, 1).text() == "失败：转换失败")
    assert window.results_table.item(0, 1).text() == "进行中"
    assert window.status_label.text() == "进行中 1，成功 0，失败 1"

    release["slow.pdf"].set()
    qtbot.waitUntil(lambda: not window._workers_by_task_id)
    assert window.results_table.item(0, 1).text() == "成功"
    assert window.results_table.item(0, 2).text() == "31"
    assert window.results_table.item(0, 3).text() == "8"
    assert window.results_table.item(1, 2).text() == ""
    assert window.status_label.text() == "进行中 0，成功 1，失败 1"
    pool.waitForDone()


def test_close_is_refused_until_blocked_import_finishes(qtbot, tmp_path, monkeypatch):
    started = Event()
    release = Event()

    class BlockingService:
        def run(self, source, role):
            started.set()
            release.wait(timeout=5)
            return ImportJobResult(44, 2, False)

    window, pool = make_window(qtbot, BlockingService())
    monkeypatch.setattr(window, "choose_files", lambda: [tmp_path / "busy.pdf"])
    window.start_selected_import()
    qtbot.waitUntil(started.is_set)

    blocked_close = QCloseEvent()
    window.closeEvent(blocked_close)

    assert not blocked_close.isAccepted()
    assert window.status_label.text() == "仍有 1 个导入任务，完成后再关闭"

    release.set()
    qtbot.waitUntil(lambda: not window._workers_by_task_id)
    allowed_close = QCloseEvent()
    window.closeEvent(allowed_close)
    assert allowed_close.isAccepted()
    pool.waitForDone()
