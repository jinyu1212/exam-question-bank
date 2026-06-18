from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QObject, QRunnable, Signal

from question_bank.domain import DocumentRole
from question_bank.services.import_job import ImportJobService


class WorkerSignals(QObject):
    succeeded = Signal(str, object)
    failed = Signal(str, str)
    finished = Signal(str)


class ImportWorker(QRunnable):
    def __init__(
        self,
        service: ImportJobService,
        source: Path,
        role: DocumentRole,
        task_id: str,
    ) -> None:
        super().__init__()
        self.service = service
        self.source = source
        self.role = role
        self.task_id = task_id
        self.signals = WorkerSignals()

    def run(self) -> None:
        try:
            result = self.service.run(self.source, self.role)
            self.signals.succeeded.emit(self.task_id, result)
        except Exception as error:
            self.signals.failed.emit(self.task_id, str(error))
        finally:
            self.signals.finished.emit(self.task_id)
