from __future__ import annotations

import sqlite3
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path

from question_bank.domain import (
    DocumentFormat,
    DocumentRole,
    ProcessingStatus,
    QuestionDraft,
)


SCHEMA = """
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS documents (
    id INTEGER PRIMARY KEY,
    original_name TEXT NOT NULL,
    format TEXT NOT NULL CHECK (format IN ('pdf', 'docx')),
    role TEXT NOT NULL CHECK (role IN ('question', 'answer', 'mixed', 'unknown')),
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
    method TEXT NOT NULL CHECK (method IN ('automatic', 'manual')),
    score REAL NOT NULL,
    confirmed INTEGER NOT NULL DEFAULT 0,
    UNIQUE (question_document_id, answer_document_id)
);
"""


class Database:
    def __init__(self, path: Path) -> None:
        self.path = path

    def connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        return connection

    @contextmanager
    def _connection(self) -> Iterator[sqlite3.Connection]:
        connection = self.connect()
        try:
            yield connection
            connection.commit()
        except Exception:
            connection.rollback()
            raise
        finally:
            connection.close()

    def initialize(self) -> None:
        with self._connection() as connection:
            connection.executescript(SCHEMA)

    def insert_document(
        self,
        *,
        original_name: str,
        document_format: DocumentFormat,
        role: DocumentRole,
        content_hash: str,
        source_path: Path,
        stored_path: Path,
        status: ProcessingStatus,
    ) -> int:
        relative_stored_path = self._relative_data_path(stored_path)

        with self._connection() as connection:
            cursor = connection.execute(
                """
                INSERT INTO documents (
                    original_name, format, role, content_hash,
                    source_path, stored_path, status
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    original_name,
                    document_format.value,
                    role.value,
                    content_hash,
                    str(source_path),
                    str(relative_stored_path),
                    status.value,
                ),
            )
            return cursor.lastrowid

    def find_document_id_by_hash(self, content_hash: str) -> int | None:
        with self._connection() as connection:
            row = connection.execute(
                "SELECT id FROM documents WHERE content_hash = ?",
                (content_hash,),
            ).fetchone()
        return None if row is None else row["id"]

    def find_document_storage_by_hash(
        self, content_hash: str
    ) -> tuple[int, Path] | None:
        with self._connection() as connection:
            row = connection.execute(
                "SELECT id, stored_path FROM documents WHERE content_hash = ?",
                (content_hash,),
            ).fetchone()
        return (
            None
            if row is None
            else (row["id"], self.path.parent.resolve() / row["stored_path"])
        )

    def replace_questions(
        self, document_id: int, questions: list[QuestionDraft]
    ) -> None:
        with self._connection() as connection:
            connection.execute(
                "DELETE FROM questions WHERE document_id = ?", (document_id,)
            )
            connection.executemany(
                """
                INSERT INTO questions (
                    document_id, original_number, normalized_number,
                    start_page, end_page, extracted_text
                ) VALUES (?, ?, ?, ?, ?, ?)
                """,
                [
                    (
                        document_id,
                        question.original_number,
                        question.normalized_number,
                        question.start_page,
                        question.end_page,
                        question.text,
                    )
                    for question in questions
                ],
            )

    def update_document_processing(
        self,
        document_id: int,
        *,
        status: ProcessingStatus,
        normalized_pdf_path: Path | None = None,
        error_message: str | None = None,
    ) -> None:
        relative_normalized_path: str | None = None
        if normalized_pdf_path is not None:
            relative_normalized_path = str(
                self._relative_data_path(normalized_pdf_path)
            )

        with self._connection() as connection:
            connection.execute(
                """
                UPDATE documents
                SET status = ?, normalized_pdf_path = ?, error_message = ?
                WHERE id = ?
                """,
                (
                    status.value,
                    relative_normalized_path,
                    error_message,
                    document_id,
                ),
            )

    def replace_questions_and_complete(
        self,
        document_id: int,
        questions: list[QuestionDraft],
        normalized_pdf_path: Path,
    ) -> None:
        relative_normalized_path = str(
            self._relative_data_path(normalized_pdf_path)
        )
        with self._connection() as connection:
            connection.execute(
                "DELETE FROM questions WHERE document_id = ?", (document_id,)
            )
            connection.executemany(
                """
                INSERT INTO questions (
                    document_id, original_number, normalized_number,
                    start_page, end_page, extracted_text
                ) VALUES (?, ?, ?, ?, ?, ?)
                """,
                [
                    (
                        document_id,
                        question.original_number,
                        question.normalized_number,
                        question.start_page,
                        question.end_page,
                        question.text,
                    )
                    for question in questions
                ],
            )
            connection.execute(
                """
                UPDATE documents
                SET status = ?, normalized_pdf_path = ?, error_message = NULL
                WHERE id = ?
                """,
                (
                    ProcessingStatus.COMPLETE.value,
                    relative_normalized_path,
                    document_id,
                ),
            )

    def get_document_processing(
        self, document_id: int
    ) -> tuple[ProcessingStatus, Path | None, str | None]:
        with self._connection() as connection:
            row = connection.execute(
                """
                SELECT status, normalized_pdf_path, error_message
                FROM documents
                WHERE id = ?
                """,
                (document_id,),
            ).fetchone()
        if row is None:
            raise KeyError(document_id)
        normalized_path = (
            None
            if row["normalized_pdf_path"] is None
            else self.path.parent.resolve() / row["normalized_pdf_path"]
        )
        return ProcessingStatus(row["status"]), normalized_path, row["error_message"]

    def _relative_data_path(self, path: Path) -> Path:
        data_root = self.path.parent.resolve()
        absolute_path = (
            path.resolve() if path.is_absolute() else (data_root / path).resolve()
        )
        return absolute_path.relative_to(data_root)

    def list_questions(self, document_id: int) -> list[QuestionDraft]:
        with self._connection() as connection:
            rows = connection.execute(
                """
                SELECT original_number, normalized_number,
                       start_page, end_page, extracted_text
                FROM questions
                WHERE document_id = ?
                ORDER BY id
                """,
                (document_id,),
            ).fetchall()
        return [
            QuestionDraft(
                original_number=row["original_number"],
                normalized_number=row["normalized_number"],
                start_page=row["start_page"],
                end_page=row["end_page"],
                text=row["extracted_text"],
            )
            for row in rows
        ]
