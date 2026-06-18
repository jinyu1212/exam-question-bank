from pathlib import Path

from question_bank.domain import DocumentRole
from question_bank.paths import AppPaths
from question_bank.services.import_job import ImportJobService
from question_bank.storage.database import Database


def test_pdf_import_is_idempotent_and_persistent(
    tmp_path: Path, two_page_question_pdf: Path
) -> None:
    paths = AppPaths.create(tmp_path / "data")
    database = Database(paths.database)
    database.initialize()
    service = ImportJobService.default(database, paths)

    first = service.run(two_page_question_pdf, DocumentRole.QUESTION)
    second = service.run(two_page_question_pdf, DocumentRole.QUESTION)

    assert second.document_id == first.document_id
    assert second.duplicate is True
    assert len(database.list_questions(first.document_id)) == 2

    reopened_database = Database(paths.database)
    reopened_database.initialize()
    assert len(reopened_database.list_questions(first.document_id)) == 2
