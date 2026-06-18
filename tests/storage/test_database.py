import sqlite3
from pathlib import Path

import pytest

from question_bank.domain import (
    DocumentFormat,
    DocumentRole,
    ProcessingStatus,
    QuestionDraft,
)
from question_bank.storage import database as database_module
from question_bank.storage.database import Database


def insert_document(
    database: Database,
    tmp_path: Path,
    *,
    content_hash: str = "abc123",
    stored_path: Path | None = None,
) -> int:
    return database.insert_document(
        original_name="高数试卷.pdf",
        document_format=DocumentFormat.PDF,
        role=DocumentRole.QUESTION,
        content_hash=content_hash,
        source_path=tmp_path / "source" / "高数试卷.pdf",
        stored_path=stored_path or tmp_path / "stored" / "高数试卷.pdf",
        status=ProcessingStatus.PENDING,
    )


def test_database_stores_relative_path_and_replaces_questions(tmp_path: Path) -> None:
    database = Database(tmp_path / "question-bank.sqlite3")
    database.initialize()
    document_id = insert_document(database, tmp_path)

    assert database.find_document_id_by_hash("abc123") == document_id
    assert database.find_document_storage_by_hash("abc123") == (
        document_id,
        tmp_path / "stored" / "高数试卷.pdf",
    )
    connection = database.connect()
    try:
        stored_path = connection.execute(
            "SELECT stored_path FROM documents WHERE id = ?", (document_id,)
        ).fetchone()["stored_path"]
    finally:
        connection.close()
    assert stored_path == str(Path("stored") / "高数试卷.pdf")
    assert not Path(stored_path).is_absolute()

    old_question = QuestionDraft("1.", "1", 1, 1, "求极限")
    new_question = QuestionDraft("2.", "2", 2, 3, "求导数")
    database.replace_questions(document_id, [old_question])
    database.replace_questions(document_id, [new_question])

    assert database.list_questions(document_id) == [new_question]


def test_document_hash_is_unique(tmp_path: Path) -> None:
    database = Database(tmp_path / "question-bank.sqlite3")
    database.initialize()
    insert_document(database, tmp_path)

    with pytest.raises(sqlite3.IntegrityError):
        insert_document(database, tmp_path)


def test_questions_require_an_existing_document(tmp_path: Path) -> None:
    database = Database(tmp_path / "question-bank.sqlite3")
    database.initialize()

    with pytest.raises(sqlite3.IntegrityError):
        database.replace_questions(999, [QuestionDraft("1.", "1", 1, 1, "求极限")])


def test_replace_questions_rolls_back_when_an_insert_fails(tmp_path: Path) -> None:
    database = Database(tmp_path / "question-bank.sqlite3")
    database.initialize()
    document_id = insert_document(database, tmp_path)
    old_question = QuestionDraft("1.", "1", 1, 1, "求极限")
    database.replace_questions(document_id, [old_question])
    invalid_question = QuestionDraft("2.", "2", 2, 2, None)  # type: ignore[arg-type]

    with pytest.raises(sqlite3.IntegrityError):
        database.replace_questions(document_id, [invalid_question])

    assert database.list_questions(document_id) == [old_question]


def test_replace_questions_and_complete_rolls_back_questions_and_status(
    tmp_path: Path,
) -> None:
    database = Database(tmp_path / "question-bank.sqlite3")
    database.initialize()
    document_id = insert_document(database, tmp_path)
    old_question = QuestionDraft("1.", "1", 1, 1, "old")
    new_question = QuestionDraft("2.", "2", 2, 2, "new")
    database.replace_questions(document_id, [old_question])
    database.update_document_processing(
        document_id, status=ProcessingStatus.PROCESSING
    )
    normalized = tmp_path / "derived" / "normalized.pdf"
    normalized.parent.mkdir()
    normalized.write_bytes(b"pdf")
    with database._connection() as connection:
        connection.execute(
            """
            CREATE TRIGGER fail_complete BEFORE UPDATE ON documents
            WHEN NEW.status = 'complete'
            BEGIN SELECT RAISE(ABORT, 'completion update failed'); END
            """
        )

    with pytest.raises(sqlite3.IntegrityError, match="completion update failed"):
        database.replace_questions_and_complete(
            document_id, [new_question], normalized
        )

    assert database.list_questions(document_id) == [old_question]
    status, normalized_path, error = database.get_document_processing(document_id)
    assert status is ProcessingStatus.PROCESSING
    assert normalized_path is None
    assert error is None


def test_stored_path_must_be_inside_database_root(tmp_path: Path) -> None:
    database = Database(tmp_path / "data" / "question-bank.sqlite3")
    database.path.parent.mkdir()
    database.initialize()

    with pytest.raises(ValueError):
        insert_document(database, tmp_path, stored_path=tmp_path / "outside.pdf")


def test_database_methods_close_connections(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    connections: list[TrackingConnection] = []
    original_connect = sqlite3.connect

    class TrackingConnection(sqlite3.Connection):
        closed = False

        def close(self) -> None:
            self.closed = True
            super().close()

    def tracking_connect(*args: object, **kwargs: object) -> TrackingConnection:
        connection = original_connect(
            *args, **kwargs, factory=TrackingConnection
        )
        connections.append(connection)
        return connection

    monkeypatch.setattr(database_module.sqlite3, "connect", tracking_connect)
    database = Database(tmp_path / "question-bank.sqlite3")

    database.initialize()
    insert_document(database, tmp_path)
    database.find_document_id_by_hash("abc123")

    assert connections
    assert all(connection.closed for connection in connections)
