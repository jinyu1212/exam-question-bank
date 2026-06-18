from pathlib import Path

from question_bank.domain import (
    DocumentFormat,
    DocumentRole,
    ProcessingStatus,
    QuestionDraft,
)
from question_bank.storage.database import Database


def test_database_stores_documents_and_replaces_questions(tmp_path: Path) -> None:
    database = Database(tmp_path / "question-bank.sqlite3")
    database.initialize()

    document_id = database.insert_document(
        original_name="高数试卷.pdf",
        document_format=DocumentFormat.PDF,
        role=DocumentRole.QUESTION,
        content_hash="abc123",
        source_path=tmp_path / "source" / "高数试卷.pdf",
        stored_path=tmp_path / "stored" / "高数试卷.pdf",
        status=ProcessingStatus.PENDING,
    )

    assert database.find_document_id_by_hash("abc123") == document_id
    assert database.find_document_storage_by_hash("abc123") == (
        document_id,
        tmp_path / "stored" / "高数试卷.pdf",
    )

    question = QuestionDraft("1.", "1", 1, 1, "求极限")
    database.replace_questions(document_id, [question])

    assert database.list_questions(document_id) == [question]
