import hashlib
import multiprocessing
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from threading import Barrier

import fitz
import pytest

from question_bank.documents import importer as importer_module
from question_bank.documents.importer import (
    DocumentImporter,
    DocumentSourceError,
    ImportIntegrityError,
    ImportLockTimeoutError,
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


def write_pdf(path: Path, text: str = "sample") -> bytes:
    document = fitz.open()
    try:
        page = document.new_page()
        page.insert_text((72, 72), text)
        document.save(path)
    finally:
        document.close()
    return path.read_bytes()


def write_docx(
    path: Path,
    *,
    include_document: bool = True,
    malformed_xml: bool = False,
) -> None:
    with zipfile.ZipFile(path, "w") as archive:
        content_types = (
            "<Types>"
            if malformed_xml
            else """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="xml" ContentType="application/xml" />
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" />
</Types>"""
        )
        archive.writestr("[Content_Types].xml", content_types)
        if include_document:
            archive.writestr(
                "word/document.xml",
                """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body />
</w:document>""",
            )


def process_import_worker(
    root: str,
    source: str,
    start_event: object,
    result_queue: object,
) -> None:
    try:
        paths = AppPaths.create(Path(root))
        database = Database(paths.database)
        start_event.wait()  # type: ignore[attr-defined]
        result = DocumentImporter(database, paths).import_file(
            Path(source), DocumentRole.QUESTION
        )
        result_queue.put(  # type: ignore[attr-defined]
            ("ok", result.document_id, str(result.stored_path))
        )
    except BaseException as error:
        result_queue.put(("error", repr(error)))  # type: ignore[attr-defined]


def test_import_file_copies_and_deduplicates_by_content_hash(
    tmp_path: Path,
) -> None:
    source = tmp_path / "高数试卷.PDF"
    content = write_pdf(source)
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


def test_import_file_rejects_docx_with_malformed_required_xml(
    tmp_path: Path,
) -> None:
    source = tmp_path / "损坏试卷.docx"
    write_docx(source, malformed_xml=True)
    importer, _, paths = make_importer(tmp_path)

    with pytest.raises(InvalidDocumentError, match="XML"):
        importer.import_file(source, DocumentRole.QUESTION)

    assert formal_assets(paths) == []
    assert_no_staging_files(paths)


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


def test_import_file_rejects_truncated_pdf_with_a_valid_header(
    tmp_path: Path,
) -> None:
    source = tmp_path / "截断试卷.pdf"
    source.write_bytes(b"%PDF-1.7\ntruncated")
    importer, _, paths = make_importer(tmp_path)

    with pytest.raises(InvalidDocumentError, match="PDF"):
        importer.import_file(source, DocumentRole.QUESTION)

    assert formal_assets(paths) == []
    assert_no_staging_files(paths)


def test_concurrent_imports_share_one_database_row_and_asset(
    tmp_path: Path,
) -> None:
    source = tmp_path / "并发试卷.pdf"
    write_pdf(source, "concurrent")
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


def test_multiprocess_imports_share_one_database_row_and_asset(
    tmp_path: Path,
) -> None:
    source = tmp_path / "多进程试卷.pdf"
    content = write_pdf(source, "multiprocess")
    _, database, paths = make_importer(tmp_path)
    context = multiprocessing.get_context("spawn")
    start_event = context.Event()
    result_queue = context.Queue()
    processes = [
        context.Process(
            target=process_import_worker,
            args=(str(paths.root), str(source), start_event, result_queue),
        )
        for _ in range(2)
    ]
    try:
        for process in processes:
            process.start()
        start_event.set()
        results = [result_queue.get(timeout=30) for _ in processes]
        for process in processes:
            process.join(timeout=30)
    finally:
        for process in processes:
            if process.is_alive():
                process.terminate()
                process.join()
        result_queue.close()

    assert all(process.exitcode == 0 for process in processes)
    assert all(result[0] == "ok" for result in results), results
    assert len({result[1] for result in results}) == 1
    connection = database.connect()
    try:
        row_count = connection.execute(
            "SELECT COUNT(*) AS count FROM documents"
        ).fetchone()["count"]
    finally:
        connection.close()
    assert row_count == 1
    assets = formal_assets(paths)
    assert len(assets) == 1
    assert assets[0].read_bytes() == content
    assert_no_staging_files(paths)


@pytest.mark.parametrize("damage", ["missing", "corrupt"])
def test_duplicate_requires_an_intact_stored_asset(
    tmp_path: Path, damage: str
) -> None:
    source = tmp_path / "原始试卷.pdf"
    write_pdf(source, "intact")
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
    content = write_pdf(source, "expected")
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
    write_pdf(source, "database failure")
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
    content = write_pdf(source, "preexisting")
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
    write_pdf(source, "interrupted")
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


def test_lock_timeout_raises_a_domain_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "锁超时.pdf"
    write_pdf(source, "lock timeout")
    importer, _, paths = make_importer(tmp_path)

    def fail_acquire(*_: object, **__: object) -> None:
        raise importer_module.FileLockTimeout(str(paths.root / ".import.lock"))

    monkeypatch.setattr(importer._process_lock, "acquire", fail_acquire)

    with pytest.raises(ImportLockTimeoutError, match="导入锁"):
        importer.import_file(source, DocumentRole.QUESTION)

    assert formal_assets(paths) == []
    assert_no_staging_files(paths)


def test_staging_cleanup_failure_does_not_mask_the_original_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "清理失败.pdf"
    write_pdf(source, "cleanup failure")
    importer, _, _ = make_importer(tmp_path)
    original_unlink = Path.unlink

    def fail_copy(*_: object, **__: object) -> None:
        raise OSError("original copy failure")

    def fail_staging_unlink(path: Path, *args: object, **kwargs: object) -> None:
        if ".staging" in path.parts:
            raise OSError("staging cleanup failure")
        original_unlink(path, *args, **kwargs)

    monkeypatch.setattr(importer_module.shutil, "copy2", fail_copy)
    monkeypatch.setattr(Path, "unlink", fail_staging_unlink)

    with pytest.raises(OSError, match="original copy failure") as caught:
        importer.import_file(source, DocumentRole.QUESTION)

    assert any(
        "staging cleanup failure" in note
        for note in getattr(caught.value, "__notes__", [])
    )
