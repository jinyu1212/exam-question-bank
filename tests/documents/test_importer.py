import hashlib
from pathlib import Path

import pytest

from question_bank.documents.importer import (
    DocumentImporter,
    UnsupportedDocumentError,
)
from question_bank.domain import DocumentFormat, DocumentRole
from question_bank.paths import AppPaths
from question_bank.storage.database import Database


def test_import_file_copies_and_deduplicates_by_content_hash(
    tmp_path: Path,
) -> None:
    content = b"%PDF-1.7 sample"
    source = tmp_path / "高数试卷.PDF"
    source.write_bytes(content)
    paths = AppPaths.create(tmp_path / "data")
    database = Database(paths.database)
    database.initialize()
    importer = DocumentImporter(database, paths)

    first = importer.import_file(source, DocumentRole.QUESTION)
    duplicate_source = tmp_path / "同内容副本.pdf"
    duplicate_source.write_bytes(content)
    second = importer.import_file(duplicate_source, DocumentRole.QUESTION)

    content_hash = hashlib.sha256(content).hexdigest()
    expected_path = paths.originals / f"{content_hash[:12]}-高数试卷.PDF"
    assert first.document_id == second.document_id
    assert first.stored_path == expected_path
    assert second.stored_path == first.stored_path
    assert first.duplicate is False
    assert second.duplicate is True
    assert first.document_format is DocumentFormat.PDF
    assert second.document_format is DocumentFormat.PDF
    assert expected_path.read_bytes() == content


def test_import_file_rejects_legacy_doc_format(tmp_path: Path) -> None:
    source = tmp_path / "旧试卷.doc"
    source.write_bytes(b"legacy word")
    paths = AppPaths.create(tmp_path / "data")
    database = Database(paths.database)
    database.initialize()

    with pytest.raises(
        UnsupportedDocumentError, match="仅支持 PDF 和 \\.docx"
    ):
        DocumentImporter(database, paths).import_file(
            source, DocumentRole.QUESTION
        )
