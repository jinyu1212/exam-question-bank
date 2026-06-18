from __future__ import annotations

import sys
from PySide6.QtWidgets import QApplication, QLabel, QMainWindow


def build_application(argv: list[str]) -> tuple[QApplication, QMainWindow]:
    app = QApplication.instance() or QApplication(argv)
    app.setApplicationName("试题分类库")
    window = QMainWindow()
    window.setWindowTitle("试题分类库")
    window.setCentralWidget(QLabel("尚未导入文件"))
    return app, window


def main() -> int:
    app, window = build_application(sys.argv)
    window.resize(1000, 700)
    window.show()
    return app.exec()
