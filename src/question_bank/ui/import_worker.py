from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QObject, QRunnable, Signal

from question_bank.domain import DocumentRole
from question_bank.services.import_job import ImportJobService


class WorkerSignals(QObject):
    succeeded = Signal(object)
    failed = Signal(str)
    finished = Signal(object)


class ImportWorker(QRunnable):
    def __init__(
        self,
        service: ImportJobService,
        source: Path,
        role: DocumentRole,
    ) -> None:
        super().__init__()
        self.service = service
        self.source = source
        self.role = role
        self.signals = WorkerSignals()

    def run(self) -> None:
        try:
            self.signals.succeeded.emit(self.service.run(self.source, self.role))
        except Exception as error:
            self.signals.failed.emit(str(error))
        finally:
            self.signals.finished.emit(self)
