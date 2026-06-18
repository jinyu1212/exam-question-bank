from __future__ import annotations

import os
import sys
from pathlib import Path

from PySide6.QtWidgets import QApplication

from question_bank.paths import AppPaths
from question_bank.services.import_job import ImportJobService
from question_bank.storage.database import Database
from question_bank.ui.main_window import MainWindow


DEFAULT_DATA_ROOT = Path(r"D:\BaiduSyncdisk\Codex共享\试题分类库软件\data")


def build_application(
    argv: list[str], data_root: Path | None = None
) -> tuple[QApplication, MainWindow]:
    app = QApplication.instance() or QApplication(argv)
    app.setApplicationName("试题分类库")
    root = data_root or Path(
        os.environ.get("QUESTION_BANK_DATA_ROOT", DEFAULT_DATA_ROOT)
    )
    paths = AppPaths.create(root)
    database = Database(paths.database)
    database.initialize()
    service = ImportJobService.default(database, paths)
    window = MainWindow(service)
    return app, window


def main() -> int:
    app, window = build_application(sys.argv)
    window.resize(1000, 700)
    window.show()
    return app.exec()
