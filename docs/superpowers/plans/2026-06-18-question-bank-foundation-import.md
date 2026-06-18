# 题库软件基础与文档导入 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 构建一个可启动的 Windows 桌面程序，能够导入 PDF/`.docx`、去重保存原文件、标准化 Word、拆分规范编号题目、建议题卷/答案卷配对，并在界面显示导入结果。

**Architecture:** 使用 `src/question_bank` 包按领域、存储、文档处理和 UI 分区。SQLite 是唯一持久化事实源；原文件和派生 PDF 存在应用数据目录。导入管线通过清晰端口隔离 Word/LibreOffice、PDF 解析与 Qt 后台任务，后续 AI 分类、答案匹配和组卷直接消费本计划生成的 `documents`、`questions` 与 `document_pairs` 数据。

**Tech Stack:** Python 3.12、PySide6、PyMuPDF、Pydantic 2、platformdirs、pywin32、pytest、pytest-qt、SQLite

---

## 范围与后续计划

本计划是已批准设计的第一个可运行里程碑。后续按依赖顺序另写并执行：

1. AI 分类、分类树、审核队列与全文检索。
2. 独立答案文件拆分及按完整层级题号匹配。
3. 自动/手动组卷与 Word/PDF 导出。
4. OCR、人工边界编辑、题目拆分/合并和复杂答案区域处理。

## 文件结构

```text
pyproject.toml                         # 构建、依赖、测试和启动入口
src/question_bank/app.py              # QApplication 入口与依赖装配
src/question_bank/domain.py           # 枚举和跨模块数据对象
src/question_bank/paths.py            # 应用数据目录
src/question_bank/storage/database.py # SQLite 初始化与仓储操作
src/question_bank/documents/importer.py   # 哈希、格式识别、去重和复制
src/question_bank/documents/converters.py # Word/LibreOffice 转 PDF
src/question_bank/documents/pdf_reader.py # PDF 带坐标文本提取
src/question_bank/documents/splitter.py   # 规范题号识别与跨页题目草稿
src/question_bank/documents/pairing.py    # 题卷/答案卷文件名匹配建议
src/question_bank/services/import_job.py  # 可测试的导入编排服务
src/question_bank/ui/import_worker.py     # Qt 后台任务适配
src/question_bank/ui/main_window.py       # 最小可用导入和结果界面
tests/...                                 # 与以上模块一一对应
```

### Task 1: 建立可安装项目骨架

**Files:**
- Create: `pyproject.toml`
- Create: `src/question_bank/__init__.py`
- Create: `src/question_bank/app.py`
- Create: `tests/test_app_smoke.py`

- [ ] **Step 1: 写一个失败的启动冒烟测试**

```python
# tests/test_app_smoke.py
from question_bank.app import build_application


def test_build_application_returns_window(qtbot):
    app, window = build_application([])
    qtbot.addWidget(window)
    assert app.applicationName() == "试题分类库"
    assert window.windowTitle() == "试题分类库"
```

- [ ] **Step 2: 运行测试并确认因模块缺失而失败**

Run: `python -m pytest tests/test_app_smoke.py -v`  
Expected: FAIL，包含 `ModuleNotFoundError: No module named 'question_bank'`。

- [ ] **Step 3: 创建项目配置与最小入口**

```toml
# pyproject.toml
[build-system]
requires = ["hatchling>=1.25"]
build-backend = "hatchling.build"

[project]
name = "question-bank-desktop"
version = "0.1.0"
requires-python = ">=3.12,<3.13"
dependencies = [
  "PySide6>=6.8,<7",
  "PyMuPDF>=1.25,<2",
  "pydantic>=2.10,<3",
  "platformdirs>=4.3,<5",
  "pywin32>=308; sys_platform == 'win32'",
]

[project.optional-dependencies]
dev = ["pytest>=8.3,<9", "pytest-qt>=4.4,<5"]

[project.scripts]
question-bank = "question_bank.app:main"

[tool.hatch.build.targets.wheel]
packages = ["src/question_bank"]

[tool.pytest.ini_options]
addopts = "-q"
testpaths = ["tests"]
```

```python
# src/question_bank/__init__.py
__all__ = ["__version__"]
__version__ = "0.1.0"
```

```python
# src/question_bank/app.py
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
```

- [ ] **Step 4: 安装开发依赖并确认测试通过**

Run: `python -m pip install -e ".[dev]"`  
Expected: exit 0，成功安装 `question-bank-desktop`。  
Run: `python -m pytest tests/test_app_smoke.py -v`  
Expected: `1 passed`。

- [ ] **Step 5: 提交骨架**

```powershell
git add pyproject.toml src/question_bank/__init__.py src/question_bank/app.py tests/test_app_smoke.py
git commit -m "build: scaffold question bank desktop app"
```

### Task 2: 定义领域对象与应用数据目录

**Files:**
- Create: `src/question_bank/domain.py`
- Create: `src/question_bank/paths.py`
- Create: `tests/test_paths.py`
- Create: `tests/test_domain.py`

- [ ] **Step 1: 写失败测试，固定枚举值和目录结构**

```python
# tests/test_domain.py
from question_bank.domain import DocumentFormat, DocumentRole, ProcessingStatus


def test_domain_enum_values_are_stable():
    assert DocumentFormat.PDF.value == "pdf"
    assert DocumentFormat.DOCX.value == "docx"
    assert DocumentRole.QUESTION.value == "question"
    assert ProcessingStatus.PENDING.value == "pending"
```

```python
# tests/test_paths.py
from question_bank.paths import AppPaths


def test_app_paths_create_expected_directories(tmp_path):
    paths = AppPaths.create(tmp_path)
    assert paths.database == tmp_path / "question_bank.sqlite3"
    assert paths.originals.is_dir()
    assert paths.derived.is_dir()
    assert paths.exports.is_dir()
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `python -m pytest tests/test_domain.py tests/test_paths.py -v`  
Expected: FAIL，提示 `question_bank.domain` 或 `question_bank.paths` 不存在。

- [ ] **Step 3: 实现稳定领域类型和路径创建**

```python
# src/question_bank/domain.py
from __future__ import annotations

from dataclasses import dataclass
from enum import StrEnum
from pathlib import Path


class DocumentFormat(StrEnum):
    PDF = "pdf"
    DOCX = "docx"


class DocumentRole(StrEnum):
    QUESTION = "question"
    ANSWER = "answer"
    MIXED = "mixed"
    UNKNOWN = "unknown"


class ProcessingStatus(StrEnum):
    PENDING = "pending"
    PROCESSING = "processing"
    COMPLETE = "complete"
    FAILED = "failed"


@dataclass(frozen=True)
class ImportedDocument:
    id: int
    original_name: str
    format: DocumentFormat
    role: DocumentRole
    content_hash: str
    source_path: Path
    stored_path: Path
    normalized_pdf_path: Path | None
    status: ProcessingStatus


@dataclass(frozen=True)
class TextBlock:
    page_number: int
    x0: float
    y0: float
    x1: float
    y1: float
    text: str


@dataclass(frozen=True)
class QuestionDraft:
    original_number: str
    normalized_number: str
    start_page: int
    end_page: int
    text: str
```

```python
# src/question_bank/paths.py
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from platformdirs import user_data_path


@dataclass(frozen=True)
class AppPaths:
    root: Path
    database: Path
    originals: Path
    derived: Path
    exports: Path

    @classmethod
    def create(cls, root: Path | None = None) -> "AppPaths":
        base = root or user_data_path("QuestionBankDesktop", "Codex", roaming=False)
        base.mkdir(parents=True, exist_ok=True)
        originals = base / "originals"
        derived = base / "derived"
        exports = base / "exports"
        for directory in (originals, derived, exports):
            directory.mkdir(parents=True, exist_ok=True)
        return cls(base, base / "question_bank.sqlite3", originals, derived, exports)
```

- [ ] **Step 4: 运行测试并确认通过**

Run: `python -m pytest tests/test_domain.py tests/test_paths.py -v`  
Expected: `2 passed`。

- [ ] **Step 5: 提交领域基础**

```powershell
git add src/question_bank/domain.py src/question_bank/paths.py tests/test_domain.py tests/test_paths.py
git commit -m "feat: define document domain and app paths"
```

### Task 3: 建立 SQLite 模式和仓储

**Files:**
- Create: `src/question_bank/storage/__init__.py`
- Create: `src/question_bank/storage/database.py`
- Create: `tests/storage/test_database.py`

- [ ] **Step 1: 写失败测试，覆盖建库、文档去重和题目保存**

```python
# tests/storage/test_database.py
from question_bank.domain import DocumentFormat, DocumentRole, ProcessingStatus, QuestionDraft
from question_bank.storage.database import Database


def test_database_inserts_document_once_and_replaces_questions(tmp_path):
    db = Database(tmp_path / "db.sqlite3")
    db.initialize()
    first_id = db.insert_document(
        original_name="高数试卷.pdf",
        document_format=DocumentFormat.PDF,
        role=DocumentRole.QUESTION,
        content_hash="abc123",
        source_path=tmp_path / "source.pdf",
        stored_path=tmp_path / "stored.pdf",
        status=ProcessingStatus.PENDING,
    )
    second_id = db.find_document_id_by_hash("abc123")
    db.replace_questions(first_id, [QuestionDraft("1.", "1", 1, 1, "求极限")])
    assert first_id == second_id
    assert db.list_questions(first_id)[0].normalized_number == "1"
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `python -m pytest tests/storage/test_database.py -v`  
Expected: FAIL，提示 `question_bank.storage.database` 不存在。

- [ ] **Step 3: 实现数据库模式和最小仓储 API**

```python
# src/question_bank/storage/database.py
from __future__ import annotations

import sqlite3
from pathlib import Path
from question_bank.domain import (
    DocumentFormat, DocumentRole, ProcessingStatus, QuestionDraft,
)


SCHEMA = """
PRAGMA foreign_keys = ON;
CREATE TABLE IF NOT EXISTS documents (
  id INTEGER PRIMARY KEY,
  original_name TEXT NOT NULL,
  format TEXT NOT NULL CHECK(format IN ('pdf','docx')),
  role TEXT NOT NULL CHECK(role IN ('question','answer','mixed','unknown')),
  content_hash TEXT NOT NULL UNIQUE,
  source_path TEXT NOT NULL,
  stored_path TEXT NOT NULL,
  normalized_pdf_path TEXT,
  status TEXT NOT NULL,
  error_message TEXT,
  created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS questions (
  id INTEGER PRIMARY KEY,
  document_id INTEGER NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
  original_number TEXT NOT NULL,
  normalized_number TEXT NOT NULL,
  start_page INTEGER NOT NULL,
  end_page INTEGER NOT NULL,
  extracted_text TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_questions_document_number
ON questions(document_id, normalized_number);
CREATE TABLE IF NOT EXISTS document_pairs (
  id INTEGER PRIMARY KEY,
  question_document_id INTEGER NOT NULL REFERENCES documents(id),
  answer_document_id INTEGER NOT NULL REFERENCES documents(id),
  method TEXT NOT NULL CHECK(method IN ('automatic','manual')),
  score REAL NOT NULL,
  confirmed INTEGER NOT NULL DEFAULT 0,
  UNIQUE(question_document_id, answer_document_id)
);
"""


class Database:
    def __init__(self, path: Path):
        self.path = path

    def connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        return connection

    def initialize(self) -> None:
        with self.connect() as connection:
            connection.executescript(SCHEMA)

    def insert_document(self, *, original_name: str, document_format: DocumentFormat,
                        role: DocumentRole, content_hash: str, source_path: Path,
                        stored_path: Path, status: ProcessingStatus) -> int:
        with self.connect() as connection:
            cursor = connection.execute(
                """INSERT INTO documents
                (original_name, format, role, content_hash, source_path, stored_path, status)
                VALUES (?, ?, ?, ?, ?, ?, ?)""",
                (original_name, document_format.value, role.value, content_hash,
                 str(source_path), str(stored_path), status.value),
            )
            return int(cursor.lastrowid)

    def find_document_id_by_hash(self, content_hash: str) -> int | None:
        with self.connect() as connection:
            row = connection.execute(
                "SELECT id FROM documents WHERE content_hash = ?", (content_hash,)
            ).fetchone()
            return int(row["id"]) if row else None

    def find_document_storage_by_hash(self, content_hash: str) -> tuple[int, Path] | None:
        with self.connect() as connection:
            row = connection.execute(
                "SELECT id, stored_path FROM documents WHERE content_hash = ?",
                (content_hash,),
            ).fetchone()
            return (int(row["id"]), Path(row["stored_path"])) if row else None

    def replace_questions(self, document_id: int, questions: list[QuestionDraft]) -> None:
        with self.connect() as connection:
            connection.execute("DELETE FROM questions WHERE document_id = ?", (document_id,))
            connection.executemany(
                """INSERT INTO questions
                (document_id, original_number, normalized_number, start_page, end_page, extracted_text)
                VALUES (?, ?, ?, ?, ?, ?)""",
                [(document_id, q.original_number, q.normalized_number, q.start_page,
                  q.end_page, q.text) for q in questions],
            )

    def list_questions(self, document_id: int) -> list[QuestionDraft]:
        with self.connect() as connection:
            rows = connection.execute(
                """SELECT original_number, normalized_number, start_page, end_page, extracted_text
                FROM questions WHERE document_id = ? ORDER BY id""", (document_id,)
            ).fetchall()
        return [QuestionDraft(row["original_number"], row["normalized_number"],
                              row["start_page"], row["end_page"], row["extracted_text"])
                for row in rows]
```

Create an empty `src/question_bank/storage/__init__.py`.

- [ ] **Step 4: 运行测试并确认通过**

Run: `python -m pytest tests/storage/test_database.py -v`  
Expected: `1 passed`。

- [ ] **Step 5: 提交存储层**

```powershell
git add src/question_bank/storage tests/storage
git commit -m "feat: add sqlite document repository"
```

### Task 4: 实现文件识别、哈希去重与安全复制

**Files:**
- Create: `src/question_bank/documents/__init__.py`
- Create: `src/question_bank/documents/importer.py`
- Create: `tests/documents/test_importer.py`

- [ ] **Step 1: 写失败测试，覆盖格式限制、去重和中文文件名**

```python
# tests/documents/test_importer.py
import pytest
from question_bank.domain import DocumentRole
from question_bank.documents.importer import DocumentImporter, UnsupportedDocumentError
from question_bank.paths import AppPaths
from question_bank.storage.database import Database


def test_importer_copies_once_and_returns_actual_stored_path(tmp_path):
    source = tmp_path / "高数试卷.PDF"
    source.write_bytes(b"%PDF-1.7 sample")
    paths = AppPaths.create(tmp_path / "data")
    db = Database(paths.database); db.initialize()
    importer = DocumentImporter(db, paths)
    first = importer.import_file(source, DocumentRole.QUESTION)
    renamed = tmp_path / "同内容副本.pdf"; renamed.write_bytes(source.read_bytes())
    second = importer.import_file(renamed, DocumentRole.QUESTION)
    assert first.document_id == second.document_id
    assert first.stored_path.name.endswith("-高数试卷.PDF")
    assert second.stored_path == first.stored_path
    assert first.stored_path.read_bytes() == source.read_bytes()


def test_importer_rejects_legacy_doc(tmp_path):
    source = tmp_path / "试卷.doc"; source.write_bytes(b"legacy")
    paths = AppPaths.create(tmp_path / "data")
    db = Database(paths.database); db.initialize()
    with pytest.raises(UnsupportedDocumentError, match="仅支持 PDF 和 .docx"):
        DocumentImporter(db, paths).import_file(source, DocumentRole.UNKNOWN)
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `python -m pytest tests/documents/test_importer.py -v`  
Expected: FAIL，提示 `question_bank.documents.importer` 不存在。

- [ ] **Step 3: 实现导入服务**

```python
# src/question_bank/documents/importer.py
from __future__ import annotations

import hashlib
import shutil
from dataclasses import dataclass
from pathlib import Path
from question_bank.domain import DocumentFormat, DocumentRole, ProcessingStatus
from question_bank.paths import AppPaths
from question_bank.storage.database import Database


class UnsupportedDocumentError(ValueError):
    pass


@dataclass(frozen=True)
class ImportResult:
    document_id: int
    stored_path: Path
    duplicate: bool
    document_format: DocumentFormat


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


class DocumentImporter:
    def __init__(self, database: Database, paths: AppPaths):
        self.database = database
        self.paths = paths

    def import_file(self, source: Path, role: DocumentRole) -> ImportResult:
        suffix = source.suffix.lower()
        formats = {".pdf": DocumentFormat.PDF, ".docx": DocumentFormat.DOCX}
        if suffix not in formats:
            raise UnsupportedDocumentError("仅支持 PDF 和 .docx 文件")
        content_hash = sha256_file(source)
        existing = self.database.find_document_storage_by_hash(content_hash)
        destination = self.paths.originals / f"{content_hash[:12]}-{source.name}"
        if existing is not None:
            existing_id, existing_path = existing
            return ImportResult(existing_id, existing_path, True, formats[suffix])
        temporary = destination.with_suffix(destination.suffix + ".part")
        shutil.copy2(source, temporary)
        temporary.replace(destination)
        document_id = self.database.insert_document(
            original_name=source.name, document_format=formats[suffix], role=role,
            content_hash=content_hash, source_path=source, stored_path=destination,
            status=ProcessingStatus.PENDING,
        )
        return ImportResult(document_id, destination, False, formats[suffix])
```

Create an empty `src/question_bank/documents/__init__.py`.

- [ ] **Step 4: 运行测试并确认通过**

Run: `python -m pytest tests/documents/test_importer.py -v`  
Expected: `2 passed`。

- [ ] **Step 5: 提交导入服务**

```powershell
git add src/question_bank/documents tests/documents/test_importer.py
git commit -m "feat: import and deduplicate source documents"
```

### Task 5: 实现 `.docx` 的 Word 优先、LibreOffice 备用转换

**Files:**
- Create: `src/question_bank/documents/converters.py`
- Create: `tests/documents/test_converters.py`

- [ ] **Step 1: 写失败测试，固定回退与输出校验行为**

```python
# tests/documents/test_converters.py
from pathlib import Path
from question_bank.documents.converters import ChainedDocxConverter


class FakeConverter:
    def __init__(self, succeeds: bool): self.succeeds = succeeds; self.calls = 0
    def convert(self, source: Path, destination: Path) -> bool:
        self.calls += 1
        if self.succeeds:
            destination.write_bytes(b"%PDF-1.7")
        return self.succeeds


def test_chained_converter_falls_back_and_requires_pdf(tmp_path):
    primary, fallback = FakeConverter(False), FakeConverter(True)
    destination = tmp_path / "normalized.pdf"
    used = ChainedDocxConverter(primary, fallback).convert(tmp_path / "a.docx", destination)
    assert used == "fallback"
    assert primary.calls == fallback.calls == 1
    assert destination.read_bytes().startswith(b"%PDF-")
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `python -m pytest tests/documents/test_converters.py -v`  
Expected: FAIL，提示 `ChainedDocxConverter` 不存在。

- [ ] **Step 3: 实现转换端口、Word 和 LibreOffice 适配器**

```python
# src/question_bank/documents/converters.py
from __future__ import annotations

import shutil
import subprocess
from pathlib import Path
from typing import Protocol


class ConversionError(RuntimeError):
    pass


class Converter(Protocol):
    def convert(self, source: Path, destination: Path) -> bool: ...


class WordComConverter:
    def convert(self, source: Path, destination: Path) -> bool:
        try:
            import win32com.client
            word = win32com.client.DispatchEx("Word.Application")
        except Exception:
            return False
        word.Visible = False
        word.DisplayAlerts = 0
        document = None
        try:
            document = word.Documents.Open(str(source.resolve()), ReadOnly=True)
            document.ExportAsFixedFormat(str(destination.resolve()), 17)
            return destination.exists()
        except Exception:
            return False
        finally:
            if document is not None:
                document.Close(False)
            word.Quit()


class LibreOfficeConverter:
    def __init__(self, executable: str = "soffice"):
        self.executable = executable

    def convert(self, source: Path, destination: Path) -> bool:
        executable = shutil.which(self.executable)
        if executable is None:
            return False
        destination.parent.mkdir(parents=True, exist_ok=True)
        completed = subprocess.run(
            [executable, "--headless", "--convert-to", "pdf", "--outdir",
             str(destination.parent), str(source)],
            capture_output=True, text=True, timeout=120, check=False,
        )
        produced = destination.parent / f"{source.stem}.pdf"
        if completed.returncode != 0 or not produced.exists():
            return False
        if produced != destination:
            produced.replace(destination)
        return True


class ChainedDocxConverter:
    def __init__(self, primary: Converter, fallback: Converter):
        self.primary, self.fallback = primary, fallback

    def convert(self, source: Path, destination: Path) -> str:
        for name, converter in (("primary", self.primary), ("fallback", self.fallback)):
            destination.unlink(missing_ok=True)
            if converter.convert(source, destination) and destination.read_bytes()[:5] == b"%PDF-":
                return name
        raise ConversionError(f"无法将 Word 转换为 PDF：{source.name}")
```

- [ ] **Step 4: 运行测试并确认通过**

Run: `python -m pytest tests/documents/test_converters.py -v`  
Expected: `1 passed`。

- [ ] **Step 5: 提交转换器**

```powershell
git add src/question_bank/documents/converters.py tests/documents/test_converters.py
git commit -m "feat: convert docx with Word and LibreOffice fallback"
```

### Task 6: 提取 PDF 文本块并按规范编号拆题

**Files:**
- Create: `src/question_bank/documents/pdf_reader.py`
- Create: `src/question_bank/documents/splitter.py`
- Create: `tests/documents/test_pdf_reader.py`
- Create: `tests/documents/test_splitter.py`
- Create: `tests/conftest.py`

- [ ] **Step 1: 写失败测试，覆盖块提取、中文编号与跨页**

```python
# tests/documents/test_splitter.py
from question_bank.domain import TextBlock
from question_bank.documents.splitter import normalize_number, split_questions


def test_normalize_number_handles_full_width_and_hierarchy():
    assert normalize_number("１．") == "1"
    assert normalize_number("一、3．") == "一/3"
    assert normalize_number("1．（2）") == "1/2"


def test_split_questions_keeps_continuation_on_next_page():
    blocks = [
        TextBlock(1, 10, 10, 500, 40, "1. 求函数极限"),
        TextBlock(2, 10, 10, 500, 40, "并说明理由"),
        TextBlock(2, 10, 80, 500, 110, "2. 求导数"),
    ]
    questions = split_questions(blocks)
    assert [(q.normalized_number, q.start_page, q.end_page) for q in questions] == [
        ("1", 1, 2), ("2", 2, 2)
    ]
    assert "说明理由" in questions[0].text
```

```python
# tests/documents/test_pdf_reader.py
from question_bank.documents.pdf_reader import extract_text_blocks


def test_extract_text_blocks_returns_one_based_pages(sample_numbered_pdf):
    blocks = extract_text_blocks(sample_numbered_pdf)
    assert blocks
    assert min(block.page_number for block in blocks) == 1
    assert any("Question" in block.text for block in blocks)
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `python -m pytest tests/documents/test_splitter.py tests/documents/test_pdf_reader.py -v`  
Expected: FAIL，提示读取器和拆题函数不存在。

- [ ] **Step 3: 实现文本块提取和保守拆题器**

```python
# src/question_bank/documents/pdf_reader.py
from pathlib import Path
import fitz
from question_bank.domain import TextBlock


def extract_text_blocks(path: str | Path) -> list[TextBlock]:
    result: list[TextBlock] = []
    with fitz.open(path) as document:
        for page_index, page in enumerate(document):
            for x0, y0, x1, y1, text, *_ in page.get_text("blocks", sort=True):
                cleaned = " ".join(text.split())
                if cleaned:
                    result.append(TextBlock(page_index + 1, x0, y0, x1, y1, cleaned))
    return result
```

```python
# src/question_bank/documents/splitter.py
from __future__ import annotations

import re
import unicodedata
from question_bank.domain import QuestionDraft, TextBlock


PREFIX = re.compile(
    r"^(?P<number>(?:[一二三四五六七八九十]+[、.]\s*)?"
    r"[0-9]+[.、．]?\s*(?:[（(][0-9]+[)）])?)\s*"
)


def normalize_number(raw: str) -> str:
    value = unicodedata.normalize("NFKC", raw).strip()
    value = re.sub(r"[.、]\s*$", "", value)
    value = re.sub(r"^([一二三四五六七八九十]+)[、.]\s*", r"\1/", value)
    value = re.sub(r"[.、]?\s*\(([0-9]+)\)$", r"/\1", value)
    return value.strip(" /")


def split_questions(blocks: list[TextBlock]) -> list[QuestionDraft]:
    drafts: list[QuestionDraft] = []
    current_number = ""
    current_raw = ""
    current_start = 0
    current_end = 0
    current_text: list[str] = []

    def flush() -> None:
        if current_number:
            drafts.append(QuestionDraft(current_raw, current_number, current_start,
                                        current_end, "\n".join(current_text).strip()))

    for block in sorted(blocks, key=lambda b: (b.page_number, b.y0, b.x0)):
        match = PREFIX.match(block.text)
        if match:
            flush()
            current_raw = match.group("number").strip()
            current_number = normalize_number(current_raw)
            current_start = current_end = block.page_number
            current_text = [block.text]
        elif current_number:
            current_end = block.page_number
            current_text.append(block.text)
    flush()
    return drafts
```

```python
# tests/conftest.py
from pathlib import Path
import fitz
import pytest


@pytest.fixture(scope="session")
def build_numbered_pdf_fixture(tmp_path_factory) -> Path:
    output = tmp_path_factory.mktemp("pdf-fixtures") / "numbered-two-page.pdf"
    document = fitz.open()
    first = document.new_page()
    first.insert_text((72, 72), "1. Question one")
    second = document.new_page()
    second.insert_text((72, 72), "continued on page two")
    second.insert_text((72, 144), "2. Question two")
    document.save(output)
    document.close()
    return output


@pytest.fixture
def sample_numbered_pdf(build_numbered_pdf_fixture: Path) -> Path:
    return build_numbered_pdf_fixture
```

- [ ] **Step 4: 运行测试并确认通过**

Run: `python -m pytest tests/documents/test_splitter.py tests/documents/test_pdf_reader.py -v`  
Expected: `3 passed`。

- [ ] **Step 5: 提交 PDF 处理**

```powershell
git add src/question_bank/documents/pdf_reader.py src/question_bank/documents/splitter.py tests/documents tests/conftest.py
git commit -m "feat: extract PDF blocks and split numbered questions"
```

### Task 7: 实现题卷/答案卷名称匹配建议

**Files:**
- Create: `src/question_bank/documents/pairing.py`
- Create: `tests/documents/test_pairing.py`

- [ ] **Step 1: 写失败测试，覆盖唯一匹配、冲突和无匹配**

```python
# tests/documents/test_pairing.py
from question_bank.documents.pairing import suggest_pairs


def test_pairing_only_accepts_unique_high_confidence_names():
    suggestions = suggest_pairs(
        ["2025高数期末试卷.pdf", "大学物理A卷.pdf"],
        ["2025高数期末参考答案.docx", "未知答案.pdf"],
    )
    assert suggestions == [("2025高数期末试卷.pdf", "2025高数期末参考答案.docx", 1.0)]


def test_pairing_rejects_ambiguous_candidates():
    assert suggest_pairs(
        ["电路分析A试卷.pdf"],
        ["电路分析A答案.pdf", "电路分析A解析.pdf"],
    ) == []
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `python -m pytest tests/documents/test_pairing.py -v`  
Expected: FAIL，提示 `suggest_pairs` 不存在。

- [ ] **Step 3: 实现保守匹配算法**

```python
# src/question_bank/documents/pairing.py
from __future__ import annotations

import re
import unicodedata
from difflib import SequenceMatcher
from pathlib import Path

ROLE_WORDS = re.compile(r"参考答案|试题答案|答案|解析|试题|试卷|题目", re.IGNORECASE)


def canonical_stem(filename: str) -> str:
    stem = unicodedata.normalize("NFKC", Path(filename).stem).lower()
    stem = ROLE_WORDS.sub("", stem)
    return re.sub(r"[\s_\-—（）()\[\]]+", "", stem)


def suggest_pairs(question_names: list[str], answer_names: list[str],
                  threshold: float = 0.88) -> list[tuple[str, str, float]]:
    output: list[tuple[str, str, float]] = []
    for question in question_names:
        qstem = canonical_stem(question)
        ranked = sorted(
            ((SequenceMatcher(None, qstem, canonical_stem(answer)).ratio(), answer)
             for answer in answer_names), reverse=True,
        )
        if not ranked or ranked[0][0] < threshold:
            continue
        if len(ranked) > 1 and abs(ranked[0][0] - ranked[1][0]) < 0.05:
            continue
        score, answer = ranked[0]
        output.append((question, answer, round(score, 3)))
    return output
```

- [ ] **Step 4: 运行测试并确认通过**

Run: `python -m pytest tests/documents/test_pairing.py -v`  
Expected: `2 passed`。

- [ ] **Step 5: 提交匹配器**

```powershell
git add src/question_bank/documents/pairing.py tests/documents/test_pairing.py
git commit -m "feat: suggest conservative question answer pairs"
```

### Task 8: 编排完整导入任务并保存题目

**Files:**
- Create: `src/question_bank/services/__init__.py`
- Create: `src/question_bank/services/import_job.py`
- Modify: `src/question_bank/storage/database.py`
- Create: `tests/services/test_import_job.py`

- [ ] **Step 1: 写失败的端到端服务测试**

```python
# tests/services/test_import_job.py
from question_bank.domain import DocumentRole
from question_bank.paths import AppPaths
from question_bank.services.import_job import ImportJobService
from question_bank.storage.database import Database


def test_import_job_persists_split_questions(tmp_path, sample_numbered_pdf):
    paths = AppPaths.create(tmp_path / "data")
    db = Database(paths.database); db.initialize()
    result = ImportJobService.default(db, paths).run(sample_numbered_pdf, DocumentRole.QUESTION)
    questions = db.list_questions(result.document_id)
    assert result.question_count == 2
    assert [question.normalized_number for question in questions] == ["1", "2"]
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `python -m pytest tests/services/test_import_job.py -v`  
Expected: FAIL，提示 `ImportJobService` 不存在。

- [ ] **Step 3: 实现编排服务和状态更新**

Add this method to `Database`:

```python
def update_document_processing(self, document_id: int, *, status: ProcessingStatus,
                               normalized_pdf_path: Path | None = None,
                               error_message: str | None = None) -> None:
    with self.connect() as connection:
        connection.execute(
            """UPDATE documents SET status = ?, normalized_pdf_path = ?, error_message = ?
            WHERE id = ?""",
            (status.value, str(normalized_pdf_path) if normalized_pdf_path else None,
             error_message, document_id),
        )
```

```python
# src/question_bank/services/import_job.py
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from question_bank.domain import DocumentFormat, DocumentRole, ProcessingStatus
from question_bank.documents.converters import (
    ChainedDocxConverter, LibreOfficeConverter, WordComConverter,
)
from question_bank.documents.importer import DocumentImporter
from question_bank.documents.pdf_reader import extract_text_blocks
from question_bank.documents.splitter import split_questions
from question_bank.paths import AppPaths
from question_bank.storage.database import Database


@dataclass(frozen=True)
class ImportJobResult:
    document_id: int
    question_count: int
    duplicate: bool


class ImportJobService:
    def __init__(self, db: Database, paths: AppPaths, converter: ChainedDocxConverter):
        self.db, self.paths, self.converter = db, paths, converter

    @classmethod
    def default(cls, db: Database, paths: AppPaths) -> "ImportJobService":
        return cls(db, paths, ChainedDocxConverter(WordComConverter(), LibreOfficeConverter()))

    def run(self, source: Path, role: DocumentRole) -> ImportJobResult:
        imported = DocumentImporter(self.db, self.paths).import_file(source, role)
        if imported.duplicate:
            return ImportJobResult(imported.document_id,
                                   len(self.db.list_questions(imported.document_id)), True)
        self.db.update_document_processing(imported.document_id,
                                           status=ProcessingStatus.PROCESSING)
        try:
            pdf_path = imported.stored_path
            if imported.document_format is DocumentFormat.DOCX:
                pdf_path = self.paths.derived / f"{imported.document_id}.pdf"
                self.converter.convert(imported.stored_path, pdf_path)
            questions = split_questions(extract_text_blocks(pdf_path))
            if not questions:
                raise ValueError("未识别到规范题号")
            self.db.replace_questions(imported.document_id, questions)
            self.db.update_document_processing(imported.document_id,
                                               status=ProcessingStatus.COMPLETE,
                                               normalized_pdf_path=pdf_path)
            return ImportJobResult(imported.document_id, len(questions), False)
        except Exception as error:
            self.db.update_document_processing(imported.document_id,
                                               status=ProcessingStatus.FAILED,
                                               error_message=str(error))
            raise
```

Create an empty `src/question_bank/services/__init__.py`. Reuse the `sample_numbered_pdf` fixture already defined in `tests/conftest.py`.

- [ ] **Step 4: 运行服务测试和全部单元测试**

Run: `python -m pytest tests/services/test_import_job.py -v`  
Expected: `1 passed`。  
Run: `python -m pytest -v`  
Expected: all tests PASS。

- [ ] **Step 5: 提交导入编排**

```powershell
git add src/question_bank/services src/question_bank/storage/database.py tests/services
git commit -m "feat: orchestrate document import and question splitting"
```

### Task 9: 建立非阻塞导入界面

**Files:**
- Create: `src/question_bank/ui/__init__.py`
- Create: `src/question_bank/ui/import_worker.py`
- Create: `src/question_bank/ui/main_window.py`
- Modify: `src/question_bank/app.py`
- Modify: `tests/test_app_smoke.py`
- Create: `tests/ui/test_main_window.py`

- [ ] **Step 1: 写失败的 UI 流程测试**

```python
# tests/ui/test_main_window.py
from pathlib import Path
from question_bank.services.import_job import ImportJobResult
from question_bank.ui.main_window import MainWindow


class ImmediateService:
    def run(self, source: Path, role):
        return ImportJobResult(document_id=7, question_count=12, duplicate=False)


def test_window_import_displays_result(qtbot, monkeypatch, tmp_path):
    source = tmp_path / "试卷.pdf"; source.write_bytes(b"%PDF-1.7")
    window = MainWindow(ImmediateService())
    qtbot.addWidget(window)
    monkeypatch.setattr(window, "choose_files", lambda: [source])
    window.start_selected_import()
    qtbot.waitUntil(lambda: window.status_label.text() == "完成：12 道题")
    assert window.results.rowCount() == 1
```

- [ ] **Step 2: 运行测试并确认失败**

Run: `python -m pytest tests/ui/test_main_window.py -v`  
Expected: FAIL，提示 `question_bank.ui.main_window` 不存在。

- [ ] **Step 3: 实现 QRunnable 工作者和最小窗口**

```python
# src/question_bank/ui/import_worker.py
from pathlib import Path
from PySide6.QtCore import QObject, QRunnable, Signal, Slot
from question_bank.domain import DocumentRole


class WorkerSignals(QObject):
    succeeded = Signal(object)
    failed = Signal(str)


class ImportWorker(QRunnable):
    def __init__(self, service, source: Path, role: DocumentRole):
        super().__init__()
        self.service, self.source, self.role = service, source, role
        self.signals = WorkerSignals()

    @Slot()
    def run(self):
        try:
            self.signals.succeeded.emit(self.service.run(self.source, self.role))
        except Exception as error:
            self.signals.failed.emit(str(error))
```

```python
# src/question_bank/ui/main_window.py
from pathlib import Path
from PySide6.QtCore import QThreadPool
from PySide6.QtWidgets import (
    QFileDialog, QLabel, QMainWindow, QPushButton, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget,
)
from question_bank.domain import DocumentRole
from question_bank.ui.import_worker import ImportWorker


class MainWindow(QMainWindow):
    def __init__(self, import_service):
        super().__init__()
        self.import_service = import_service
        self.thread_pool = QThreadPool.globalInstance()
        self.setWindowTitle("试题分类库")
        self.import_button = QPushButton("导入 PDF / Word")
        self.status_label = QLabel("尚未导入文件")
        self.results = QTableWidget(0, 2)
        self.results.setHorizontalHeaderLabels(["文档 ID", "题目数"])
        layout = QVBoxLayout()
        for widget in (self.import_button, self.status_label, self.results):
            layout.addWidget(widget)
        container = QWidget(); container.setLayout(layout); self.setCentralWidget(container)
        self.import_button.clicked.connect(self.start_selected_import)

    def choose_files(self) -> list[Path]:
        names, _ = QFileDialog.getOpenFileNames(
            self, "选择试卷", "", "试卷文件 (*.pdf *.docx)"
        )
        return [Path(name) for name in names]

    def start_selected_import(self) -> None:
        for source in self.choose_files():
            self.status_label.setText(f"处理中：{source.name}")
            worker = ImportWorker(self.import_service, source, DocumentRole.UNKNOWN)
            worker.signals.succeeded.connect(self._show_success)
            worker.signals.failed.connect(self._show_failure)
            self.thread_pool.start(worker)

    def _show_success(self, result) -> None:
        row = self.results.rowCount(); self.results.insertRow(row)
        self.results.setItem(row, 0, QTableWidgetItem(str(result.document_id)))
        self.results.setItem(row, 1, QTableWidgetItem(str(result.question_count)))
        self.status_label.setText(f"完成：{result.question_count} 道题")

    def _show_failure(self, message: str) -> None:
        self.status_label.setText(f"失败：{message}")
```

Replace `src/question_bank/app.py` with:

```python
from __future__ import annotations

import sys
from pathlib import Path
from PySide6.QtWidgets import QApplication
from question_bank.paths import AppPaths
from question_bank.services.import_job import ImportJobService
from question_bank.storage.database import Database
from question_bank.ui.main_window import MainWindow


def build_application(argv: list[str], data_root: Path | None = None) -> tuple[QApplication, MainWindow]:
    app = QApplication.instance() or QApplication(argv)
    app.setApplicationName("试题分类库")
    paths = AppPaths.create(data_root)
    database = Database(paths.database)
    database.initialize()
    window = MainWindow(ImportJobService.default(database, paths))
    return app, window


def main() -> int:
    app, window = build_application(sys.argv)
    window.resize(1000, 700)
    window.show()
    return app.exec()
```

Create an empty `src/question_bank/ui/__init__.py`.

Replace `tests/test_app_smoke.py` so the full suite never writes to the real user profile:

```python
from question_bank.app import build_application


def test_build_application_returns_window(qtbot, tmp_path):
    app, window = build_application([], data_root=tmp_path / "app-data")
    qtbot.addWidget(window)
    assert app.applicationName() == "试题分类库"
    assert window.windowTitle() == "试题分类库"
```

- [ ] **Step 4: 运行 UI 测试并手工启动**

Run: `python -m pytest tests/ui/test_main_window.py -v`  
Expected: `1 passed`。  
Run: `question-bank`  
Expected: 窗口打开；选择规范编号 PDF 后状态显示题目数量，操作期间窗口可移动且不冻结。

- [ ] **Step 5: 提交 UI 垂直切片**

```powershell
git add src/question_bank/app.py src/question_bank/ui tests/test_app_smoke.py tests/ui
git commit -m "feat: add non-blocking desktop import workflow"
```

### Task 10: 完成里程碑回归与文档

**Files:**
- Create: `README.md`
- Create: `tests/integration/test_import_milestone.py`
- Modify: `.gitignore`

- [ ] **Step 1: 写里程碑集成测试**

```python
# tests/integration/test_import_milestone.py
from question_bank.domain import DocumentRole
from question_bank.paths import AppPaths
from question_bank.services.import_job import ImportJobService
from question_bank.storage.database import Database


def test_pdf_import_is_idempotent_and_persistent(tmp_path, sample_numbered_pdf):
    paths = AppPaths.create(tmp_path / "data")
    db = Database(paths.database); db.initialize()
    service = ImportJobService.default(db, paths)
    first = service.run(sample_numbered_pdf, DocumentRole.QUESTION)
    second = service.run(sample_numbered_pdf, DocumentRole.QUESTION)
    assert first.document_id == second.document_id
    assert second.duplicate is True
    assert len(db.list_questions(first.document_id)) == 2
```

- [ ] **Step 2: 运行全部测试和包检查**

Run: `python -m pytest -v`  
Expected: all tests PASS。  
Run: `python -m pip check`  
Expected: `No broken requirements found.`

- [ ] **Step 3: 编写可复现的 README**

```markdown
# 试题分类库

## 开发环境

1. 安装 Python 3.12。
2. 运行 `python -m pip install -e ".[dev]"`。
3. 运行 `python -m pytest -v`。
4. 运行 `question-bank` 启动桌面程序。

## 当前里程碑

- 导入并去重保存 PDF/`.docx`。
- `.docx` 优先使用 Microsoft Word，失败时使用 LibreOffice。
- 从带文本层 PDF 中识别规范编号并保存题目草稿。
- 自动建议高置信度题卷/答案卷文件配对；不确定结果留给人工。

应用数据默认保存在 Windows 用户数据目录 `QuestionBankDesktop` 下。
```

Append these entries to `.gitignore`:

```gitignore
.venv/
__pycache__/
*.py[cod]
.pytest_cache/
*.egg-info/
dist/
build/
```

- [ ] **Step 4: 重新验证干净环境入口**

Run: `python -m pytest -v`  
Expected: all tests PASS。  
Run: `git status --short`  
Expected: 只显示本任务计划中的 `README.md`、测试和 `.gitignore` 修改。

- [ ] **Step 5: 提交里程碑**

```powershell
git add README.md tests/integration/test_import_milestone.py .gitignore
git commit -m "docs: verify foundation import milestone"
```

## 完成定义

- `python -m pytest -v` 全部通过。
- `question-bank` 可在 Windows 打开且导入任务不阻塞 UI。
- 同一文件重复导入不重复写库。
- PDF 与 `.docx` 都进入统一 PDF 拆题管线。
- 规范编号题目持久化到 SQLite；无法拆题的文件显示明确失败原因。
- 名称匹配只产生唯一高置信度建议，不确定情况不自动关联。
- 本里程碑完成后再编写并执行“AI 分类、审核与检索”计划。
