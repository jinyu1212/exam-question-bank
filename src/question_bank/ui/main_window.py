from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QThreadPool, Slot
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
        self._active_workers: set[ImportWorker] = set()

        self.setWindowTitle("试题分类库")
        self.import_button = QPushButton("导入 PDF / Word")
        self.status_label = QLabel("尚未导入文件")
        self.results_table = QTableWidget(0, 2)
        self.results_table.setHorizontalHeaderLabels(["文档ID", "题目数"])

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
        for source in self.choose_files():
            worker = ImportWorker(
                self.service,
                source,
                DocumentRole.UNKNOWN,
            )
            worker.signals.succeeded.connect(self._import_succeeded)
            worker.signals.failed.connect(self._import_failed)
            worker.signals.finished.connect(self._worker_finished)
            self._active_workers.add(worker)
            self.thread_pool.start(worker)

    @Slot(object)
    def _import_succeeded(self, result: ImportJobResult) -> None:
        row = self.results_table.rowCount()
        self.results_table.insertRow(row)
        self.results_table.setItem(row, 0, QTableWidgetItem(str(result.document_id)))
        self.results_table.setItem(row, 1, QTableWidgetItem(str(result.question_count)))
        self.status_label.setText(f"完成：{result.question_count} 道题")

    @Slot(str)
    def _import_failed(self, message: str) -> None:
        self.status_label.setText(f"失败：{message}")

    @Slot(object)
    def _worker_finished(self, worker: ImportWorker) -> None:
        self._active_workers.discard(worker)
