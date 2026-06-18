from __future__ import annotations

from pathlib import Path
from uuid import uuid4

from PySide6.QtCore import QThreadPool, Slot
from PySide6.QtGui import QCloseEvent
from PySide6.QtWidgets import (
    QFileDialog,
    QLabel,
    QMainWindow,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from question_bank.domain import DocumentRole
from question_bank.services.import_job import ImportJobResult, ImportJobService
from question_bank.ui.import_worker import ImportWorker


class MainWindow(QMainWindow):
    def __init__(
        self,
        service: ImportJobService,
        thread_pool: QThreadPool | None = None,
    ) -> None:
        super().__init__()
        self.service = service
        self.thread_pool = thread_pool or QThreadPool.globalInstance()
        self._workers_by_task_id: dict[str, ImportWorker] = {}
        self._rows_by_task_id: dict[str, int] = {}
        self._task_states: dict[str, str] = {}
        self._question_counts: dict[str, int] = {}

        self.setWindowTitle("试题分类库")
        self.import_button = QPushButton("导入 PDF / Word")
        self.status_label = QLabel("尚未导入文件")
        self.results_table = QTableWidget(0, 4)
        self.results_table.setHorizontalHeaderLabels(
            ["文件名", "任务状态", "文档ID", "题目数"]
        )

        layout = QVBoxLayout()
        layout.addWidget(self.import_button)
        layout.addWidget(self.status_label)
        layout.addWidget(self.results_table)
        central_widget = QWidget()
        central_widget.setLayout(layout)
        self.setCentralWidget(central_widget)

        self.import_button.clicked.connect(self.start_selected_import)

    def choose_files(self) -> list[Path]:
        filenames, _ = QFileDialog.getOpenFileNames(
            self,
            "选择试卷文件",
            "",
            "试卷文件 (*.pdf *.docx)",
        )
        return [Path(filename) for filename in filenames]

    @Slot()
    def start_selected_import(self) -> None:
        pending_workers: list[ImportWorker] = []
        for source in self.choose_files():
            task_id = uuid4().hex
            worker = ImportWorker(
                self.service,
                source,
                DocumentRole.UNKNOWN,
                task_id,
            )
            worker.signals.succeeded.connect(self._import_succeeded)
            worker.signals.failed.connect(self._import_failed)
            worker.signals.finished.connect(self._worker_finished)

            row = self.results_table.rowCount()
            self.results_table.insertRow(row)
            self.results_table.setItem(row, 0, QTableWidgetItem(source.name))
            self.results_table.setItem(row, 1, QTableWidgetItem("进行中"))
            self.results_table.setItem(row, 2, QTableWidgetItem(""))
            self.results_table.setItem(row, 3, QTableWidgetItem(""))
            self._rows_by_task_id[task_id] = row
            self._workers_by_task_id[task_id] = worker
            self._task_states[task_id] = "running"
            pending_workers.append(worker)

        self._update_summary()
        for worker in pending_workers:
            self.thread_pool.start(worker)

    @Slot(str, object)
    def _import_succeeded(self, task_id: str, result: ImportJobResult) -> None:
        row = self._rows_by_task_id[task_id]
        self.results_table.item(row, 1).setText("成功")
        self.results_table.item(row, 2).setText(str(result.document_id))
        self.results_table.item(row, 3).setText(str(result.question_count))
        self._task_states[task_id] = "success"
        self._question_counts[task_id] = result.question_count
        self._update_summary()

    @Slot(str, str)
    def _import_failed(self, task_id: str, message: str) -> None:
        row = self._rows_by_task_id[task_id]
        self.results_table.item(row, 1).setText(f"失败：{message}")
        self._task_states[task_id] = "failed"
        self._update_summary()

    @Slot(str)
    def _worker_finished(self, task_id: str) -> None:
        self._workers_by_task_id.pop(task_id, None)
        self._update_summary()

    def _update_summary(self) -> None:
        if not self._task_states:
            self.status_label.setText("尚未导入文件")
            return

        running = sum(state == "running" for state in self._task_states.values())
        succeeded = sum(state == "success" for state in self._task_states.values())
        failed = sum(state == "failed" for state in self._task_states.values())
        if len(self._task_states) == 1 and running == 0:
            task_id, state = next(iter(self._task_states.items()))
            if state == "success":
                self.status_label.setText(
                    f"完成：{self._question_counts[task_id]} 道题"
                )
            else:
                row = self._rows_by_task_id[task_id]
                self.status_label.setText(self.results_table.item(row, 1).text())
            return
        self.status_label.setText(
            f"进行中 {running}，成功 {succeeded}，失败 {failed}"
        )

    def closeEvent(self, event: QCloseEvent) -> None:
        active_count = len(self._workers_by_task_id)
        if active_count:
            event.ignore()
            self.status_label.setText(
                f"仍有 {active_count} 个导入任务，完成后再关闭"
            )
            return
        super().closeEvent(event)
