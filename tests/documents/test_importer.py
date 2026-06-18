import hashlib
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from threading import Barrier

import pytest

from question_bank.documents import importer as importer_module
from question_bank.documents.importer import (
    DocumentImporter,
    DocumentSourceError,
    ImportIntegrityError,
    InvalidDocumentError,
    UnsupportedDocumentError,
)
from question_bank.domain import DocumentFormat, DocumentRole
from question_bank.paths import AppPaths
from question_bank.storage.database import Database


def make_importer(tmp_path: Path) -> tuple[DocumentImporter, Database, AppPaths]:
    paths = AppPaths.create(tmp_path / "data")
    database = Database(paths.database)
    database.initialize()
    return DocumentImporter(database, paths), database, paths


def formal_assets(paths: AppPaths) -> list[Path]:
    return [
        path
        for path in paths.originals.rglob("*")
        if path.is_file() and ".staging" not in path.parts
    ]


def assert_no_staging_files(paths: AppPaths) -> None:
    staging = paths.originals / ".staging"
    assert not staging.exists() or not any(staging.iterdir())


def write_docx(path: Path, *, include_document: bool = True) -> None:
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types />")
        if include_document:
            archive.writestr("word/document.xml", "<document />")


def test_import_file_copies_and_deduplicates_by_content_hash(
    tmp_path: Path,
) -> None:
    content = b"%PDF-1.7 sample"
    source = tmp_path / "高数试卷.PDF"
    source.write_bytes(content)
    importer, _, paths = make_importer(tmp_path)

    first = importer.import_file(source, DocumentRole.QUESTION)
    duplicate_source = tmp_path / "同内容副本.pdf"
    duplicate_source.write_bytes(content)
    second = importer.import_file(duplicate_source, DocumentRole.QUESTION)

    content_hash = hashlib.sha256(content).hexdigest()
    expected_path = (
        paths.originals
        / content_hash
        / f"{content_hash[:12]}-高数试卷.PDF"
    )
    assert first.document_id == second.document_id
    assert first.stored_path == expected_path
    assert second.stored_path == first.stored_path
    assert first.duplicate is False
    assert second.duplicate is True
    assert first.document_format is DocumentFormat.PDF
    assert second.document_format is DocumentFormat.PDF
    assert expected_path.read_bytes() == content
    assert_no_staging_files(paths)


def test_import_file_rejects_legacy_doc_format(tmp_path: Path) -> None:
    source = tmp_path / "旧试卷.doc"
    source.write_bytes(b"legacy word")
    importer, _, _ = make_importer(tmp_path)

    with pytest.raises(
        UnsupportedDocumentError, match="仅支持 PDF 和 \\.docx"
    ):
        importer.import_file(source, DocumentRole.QUESTION)


@pytest.mark.parametrize("source_kind", ["missing", "directory"])
def test_import_file_rejects_invalid_source_path(
    tmp_path: Path, source_kind: str
) -> None:
    source = tmp_path / "source.pdf"
    if source_kind == "directory":
        source.mkdir()
    importer, _, _ = make_importer(tmp_path)

    with pytest.raises(DocumentSourceError, match="源文件"):
        importer.import_file(source, DocumentRole.QUESTION)


def test_import_file_accepts_a_structurally_valid_docx(tmp_path: Path) -> None:
    source = tmp_path / "试卷.docx"
    write_docx(source)
    importer, _, _ = make_importer(tmp_path)

    result = importer.import_file(source, DocumentRole.QUESTION)

    assert result.document_format is DocumentFormat.DOCX
    assert result.stored_path.read_bytes() == source.read_bytes()


@pytest.mark.parametrize("extension", [".pdf", ".docx"])
def test_import_file_rejects_disguised_or_damaged_documents(
    tmp_path: Path, extension: str
) -> None:
    source = tmp_path / f"伪装文件{extension}"
    if extension == ".pdf":
        source.write_bytes(b"not a pdf")
    else:
        write_docx(source, include_document=False)
    importer, database, paths = make_importer(tmp_path)

    with pytest.raises(InvalidDocumentError, match="无效"):
        importer.import_file(source, DocumentRole.QUESTION)

    assert formal_assets(paths) == []
    assert_no_staging_files(paths)
    assert database.find_document_id_by_hash(
        hashlib.sha256(source.read_bytes()).hexdigest()
    ) is None


def test_concurrent_imports_share_one_database_row_and_asset(
    tmp_path: Path,
) -> None:
    source = tmp_path / "并发试卷.pdf"
    source.write_bytes(b"%PDF-1.7 concurrent")
    importer, _, paths = make_importer(tmp_path)
    barrier = Barrier(8)

    def import_concurrently() -> object:
        barrier.wait()
        return importer.import_file(source, DocumentRole.QUESTION)

    with ThreadPoolExecutor(max_workers=8) as executor:
        results = list(executor.map(lambda _: import_concurrently(), range(8)))

    assert len({result.document_id for result in results}) == 1
    assert sum(not result.duplicate for result in results) == 1
    assert len(formal_assets(paths)) == 1
    assert_no_staging_files(paths)


@pytest.mark.parametrize("damage", ["missing", "corrupt"])
def test_duplicate_requires_an_intact_stored_asset(
    tmp_path: Path, damage: str
) -> None:
    source = tmp_path / "原始试卷.pdf"
    source.write_bytes(b"%PDF-1.7 intact")
    importer, _, paths = make_importer(tmp_path)
    first = importer.import_file(source, DocumentRole.QUESTION)
    if damage == "missing":
        first.stored_path.unlink()
    else:
        first.stored_path.write_bytes(b"%PDF-1.7 corrupt")

    with pytest.raises(ImportIntegrityError, match="完整性"):
        importer.import_file(source, DocumentRole.QUESTION)

    assert_no_staging_files(paths)


def test_existing_destination_with_wrong_hash_is_not_overwritten(
    tmp_path: Path,
) -> None:
    source = tmp_path / "碰撞试卷.pdf"
    content = b"%PDF-1.7 expected"
    source.write_bytes(content)
    importer, _, paths = make_importer(tmp_path)
    content_hash = hashlib.sha256(content).hexdigest()
    destination = (
        paths.originals
        / content_hash
        / f"{content_hash[:12]}-{source.name}"
    )
    destination.parent.mkdir(parents=True)
    destination.write_bytes(b"do not overwrite")

    with pytest.raises(ImportIntegrityError, match="完整性"):
        importer.import_file(source, DocumentRole.QUESTION)

    assert destination.read_bytes() == b"do not overwrite"
    assert_no_staging_files(paths)


def test_database_failure_removes_only_the_asset_created_by_this_import(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "写库失败.pdf"
    source.write_bytes(b"%PDF-1.7 database failure")
    importer, database, paths = make_importer(tmp_path)
    content_hash = hashlib.sha256(source.read_bytes()).hexdigest()

    def fail_insert(**_: object) -> int:
        raise RuntimeError("injected database failure")

    monkeypatch.setattr(database, "insert_document", fail_insert)

    with pytest.raises(RuntimeError, match="injected database failure"):
        importer.import_file(source, DocumentRole.QUESTION)

    assert formal_assets(paths) == []
    assert not (paths.originals / content_hash).exists()
    assert_no_staging_files(paths)
    assert database.find_document_id_by_hash(content_hash) is None


def test_database_failure_does_not_remove_a_preexisting_valid_asset(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "既有资产.pdf"
    content = b"%PDF-1.7 preexisting"
    source.write_bytes(content)
    importer, database, paths = make_importer(tmp_path)
    content_hash = hashlib.sha256(content).hexdigest()
    destination = (
        paths.originals
        / content_hash
        / f"{content_hash[:12]}-{source.name}"
    )
    destination.parent.mkdir(parents=True)
    destination.write_bytes(content)

    def fail_insert(**_: object) -> int:
        raise RuntimeError("injected database failure")

    monkeypatch.setattr(database, "insert_document", fail_insert)

    with pytest.raises(RuntimeError, match="injected database failure"):
        importer.import_file(source, DocumentRole.QUESTION)

    assert destination.read_bytes() == content
    assert_no_staging_files(paths)
    assert database.find_document_id_by_hash(content_hash) is None


def test_copy_interruption_leaves_no_staging_asset_or_database_row(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "复制中断.pdf"
    source.write_bytes(b"%PDF-1.7 interrupted")
    importer, database, paths = make_importer(tmp_path)
    content_hash = hashlib.sha256(source.read_bytes()).hexdigest()

    def interrupted_copy(source_path: Path, destination: Path) -> None:
        destination.write_bytes(source_path.read_bytes()[:5])
        raise OSError("copy interrupted")

    monkeypatch.setattr(importer_module.shutil, "copy2", interrupted_copy)

    with pytest.raises(OSError, match="copy interrupted"):
        importer.import_file(source, DocumentRole.QUESTION)

    assert formal_assets(paths) == []
    assert_no_staging_files(paths)
    assert database.find_document_id_by_hash(content_hash) is None
