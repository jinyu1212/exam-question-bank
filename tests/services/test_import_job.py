from __future__ import annotations

import shutil
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import fitz
import pytest

from question_bank.domain import DocumentFormat, DocumentRole, ProcessingStatus
from question_bank.documents.converters import ConversionError, WordComConverter
from question_bank.documents.importer import DocumentImporter
from question_bank.paths import AppPaths
from question_bank.services.import_job import ImportJobService
from question_bank.storage.database import Database


@pytest.fixture
def app(tmp_path: Path) -> tuple[Database, AppPaths]:
    paths = AppPaths.create(tmp_path / "data")
    database = Database(paths.database)
    database.initialize()
    return database, paths


@pytest.fixture
def sample_numbered_pdf(two_page_question_pdf: Path) -> Path:
    return two_page_question_pdf


def test_default_service_uses_stable_data_root_word_lock(
    app: tuple[Database, AppPaths],
) -> None:
    database, paths = app

    service = ImportJobService.default(database, paths)

    primary = service.converter.primary  # type: ignore[attr-defined]
    assert isinstance(primary, WordComConverter)
    assert primary.lock_path == paths.derived / ".word-conversion.lock"


def test_run_imports_pdf_and_saves_numbered_questions(
    app: tuple[Database, AppPaths], sample_numbered_pdf: Path
) -> None:
    database, paths = app

    result = ImportJobService.default(database, paths).run(
        sample_numbered_pdf, DocumentRole.QUESTION
    )

    assert result.question_count == 2
    assert result.duplicate is False
    assert [
        question.normalized_number
        for question in database.list_questions(result.document_id)
    ] == ["1", "2"]
    status, normalized_path, error = database.get_document_processing(
        result.document_id
    )
    assert status is ProcessingStatus.COMPLETE
    assert normalized_path is not None and normalized_path.exists()
    assert error is None


def test_duplicate_returns_existing_count_without_processing_again(
    app: tuple[Database, AppPaths],
    sample_numbered_pdf: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    database, paths = app
    service = ImportJobService.default(database, paths)
    first = service.run(sample_numbered_pdf, DocumentRole.QUESTION)

    def unexpected(*args: object, **kwargs: object) -> None:
        raise AssertionError("duplicate must not be converted or extracted")

    monkeypatch.setattr("question_bank.services.import_job.extract_text_blocks", unexpected)
    monkeypatch.setattr(service.converter, "convert", unexpected)

    duplicate = service.run(sample_numbered_pdf, DocumentRole.QUESTION)

    assert duplicate.document_id == first.document_id
    assert duplicate.question_count == 2
    assert duplicate.duplicate is True


def test_docx_uses_injected_converter_and_saves_questions(
    app: tuple[Database, AppPaths],
    tmp_path: Path,
    sample_numbered_pdf: Path,
) -> None:
    database, paths = app
    source = tmp_path / "questions.docx"
    _write_minimal_docx(source)
    calls: list[tuple[Path, Path]] = []

    class FakeConverter:
        def convert(self, input_path: Path, destination: Path) -> str:
            calls.append((input_path, destination))
            shutil.copyfile(sample_numbered_pdf, destination)
            return "primary"

    result = ImportJobService(database, paths, FakeConverter()).run(
        source, DocumentRole.QUESTION
    )

    assert result.question_count == 2
    assert len(calls) == 1
    assert calls[0][0].parent.parent == paths.originals
    assert calls[0][1] == paths.derived / f"{result.document_id}.pdf"
    assert calls[0][1].read_bytes().startswith(b"%PDF-")


def test_pdf_without_numbered_questions_records_failed_status(
    app: tuple[Database, AppPaths], tmp_path: Path
) -> None:
    database, paths = app
    source = tmp_path / "unnumbered.pdf"
    document = fitz.open()
    page = document.new_page()
    page.insert_text((72, 72), "No numbered question here")
    document.save(source)
    document.close()

    with pytest.raises(ValueError, match="未识别到规范题号"):
        ImportJobService.default(database, paths).run(
            source, DocumentRole.QUESTION
        )

    document_id = database.find_document_id_by_hash(_sha256(source))
    assert document_id is not None
    status, normalized_path, error = database.get_document_processing(document_id)
    assert status is ProcessingStatus.FAILED
    assert normalized_path is None
    assert error == "未识别到规范题号"


def test_atomic_completion_failure_does_not_leave_new_questions(
    app: tuple[Database, AppPaths],
    sample_numbered_pdf: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    database, paths = app
    monkeypatch.setattr(
        database,
        "replace_questions_and_complete",
        lambda *args, **kwargs: (_ for _ in ()).throw(
            RuntimeError("completion update failed")
        ),
        raising=False,
    )

    with pytest.raises(RuntimeError, match="completion update failed"):
        ImportJobService.default(database, paths).run(
            sample_numbered_pdf, DocumentRole.QUESTION
        )

    document_id = database.find_document_id_by_hash(_sha256(sample_numbered_pdf))
    assert document_id is not None
    status, normalized_path, error = database.get_document_processing(document_id)
    assert status is ProcessingStatus.FAILED
    assert normalized_path is None
    assert error == "completion update failed"
    assert database.list_questions(document_id) == []


@pytest.mark.parametrize(
    "stale_status", [ProcessingStatus.FAILED, ProcessingStatus.PROCESSING]
)
def test_duplicate_failed_or_stale_processing_document_is_retried(
    app: tuple[Database, AppPaths],
    sample_numbered_pdf: Path,
    stale_status: ProcessingStatus,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    database, paths = app
    imported = DocumentImporter(database, paths).import_file(
        sample_numbered_pdf, DocumentRole.QUESTION
    )
    database.update_document_processing(imported.document_id, status=stale_status)

    result = ImportJobService.default(database, paths).run(
        sample_numbered_pdf, DocumentRole.QUESTION
    )

    assert result.document_id == imported.document_id
    assert result.question_count == 2
    assert result.duplicate is True
    assert database.get_document_processing(imported.document_id)[0] is ProcessingStatus.COMPLETE


def test_complete_document_without_questions_is_reprocessed(
    app: tuple[Database, AppPaths], sample_numbered_pdf: Path
) -> None:
    database, paths = app
    imported = DocumentImporter(database, paths).import_file(
        sample_numbered_pdf, DocumentRole.QUESTION
    )
    database.update_document_processing(
        imported.document_id,
        status=ProcessingStatus.COMPLETE,
        normalized_pdf_path=imported.stored_path,
    )

    result = ImportJobService.default(database, paths).run(
        sample_numbered_pdf, DocumentRole.QUESTION
    )

    assert result.question_count == 2
    assert result.duplicate is True


def test_concurrent_duplicate_waits_and_only_extracts_once(
    app: tuple[Database, AppPaths],
    sample_numbered_pdf: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    database, paths = app
    import question_bank.services.import_job as import_job_module

    real_extract = import_job_module.extract_text_blocks
    extraction_count = 0
    counter_lock = threading.Lock()

    def slow_extract(path: Path):
        nonlocal extraction_count
        with counter_lock:
            extraction_count += 1
        time.sleep(0.15)
        return real_extract(path)

    monkeypatch.setattr(import_job_module, "extract_text_blocks", slow_extract)
    services = [
        ImportJobService.default(database, paths),
        ImportJobService.default(database, paths),
    ]
    with ThreadPoolExecutor(max_workers=2) as executor:
        results = list(
            executor.map(
                lambda service: service.run(
                    sample_numbered_pdf, DocumentRole.QUESTION
                ),
                services,
            )
        )

    assert {result.document_id for result in results} == {results[0].document_id}
    assert [result.question_count for result in results] == [2, 2]
    assert extraction_count == 1
    assert (paths.root / ".jobs").resolve().parent == paths.root.resolve()
    assert (paths.root / ".jobs").is_dir()


def test_docx_converter_false_is_failure_even_if_it_leaves_a_pdf(
    app: tuple[Database, AppPaths],
    tmp_path: Path,
    sample_numbered_pdf: Path,
) -> None:
    database, paths = app
    source = tmp_path / "questions.docx"
    _write_minimal_docx(source)

    class FalseConverter:
        def convert(self, input_path: Path, destination: Path) -> bool:
            shutil.copyfile(sample_numbered_pdf, destination)
            return False

    with pytest.raises(ConversionError, match="invalid result"):
        ImportJobService(database, paths, FalseConverter()).run(
            source, DocumentRole.QUESTION
        )

    document_id = database.find_document_id_by_hash(_sha256(source))
    assert document_id is not None
    assert database.list_questions(document_id) == []
    assert database.get_document_processing(document_id)[0] is ProcessingStatus.FAILED


def test_job_lock_timeout_does_not_change_complete_document(
    app: tuple[Database, AppPaths],
    sample_numbered_pdf: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    database, paths = app
    from filelock import Timeout

    completed = ImportJobService.default(database, paths).run(
        sample_numbered_pdf, DocumentRole.QUESTION
    )
    original_questions = database.list_questions(completed.document_id)

    class TimeoutLock:
        def __init__(self, *args: object, **kwargs: object) -> None:
            pass

        def acquire(self, *args: object, **kwargs: object) -> None:
            raise Timeout("busy.lock")

    monkeypatch.setattr("question_bank.services.import_job.FileLock", TimeoutLock)

    with pytest.raises(RuntimeError, match="处理锁超时"):
        ImportJobService.default(database, paths).run(
            sample_numbered_pdf, DocumentRole.QUESTION
        )

    status, normalized_path, error = database.get_document_processing(
        completed.document_id
    )
    assert status is ProcessingStatus.COMPLETE
    assert normalized_path is not None
    assert error is None
    assert database.list_questions(completed.document_id) == original_questions


def test_job_lock_io_failure_is_wrapped_without_changing_pending_status(
    app: tuple[Database, AppPaths],
    sample_numbered_pdf: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    database, paths = app

    class BrokenLock:
        def __init__(self, *args: object, **kwargs: object) -> None:
            pass

        def acquire(self, *args: object, **kwargs: object) -> None:
            raise OSError("lock filesystem unavailable")

    monkeypatch.setattr("question_bank.services.import_job.FileLock", BrokenLock)

    with pytest.raises(RuntimeError, match="处理锁失败") as caught:
        ImportJobService.default(database, paths).run(
            sample_numbered_pdf, DocumentRole.QUESTION
        )

    assert isinstance(caught.value.__cause__, OSError)
    document_id = database.find_document_id_by_hash(_sha256(sample_numbered_pdf))
    assert document_id is not None
    status, _, error = database.get_document_processing(document_id)
    assert status is ProcessingStatus.PENDING
    assert error is None


def test_failed_status_update_keeps_original_exception_as_primary(
    app: tuple[Database, AppPaths],
    sample_numbered_pdf: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    database, paths = app
    service = ImportJobService.default(database, paths)
    monkeypatch.setattr(
        "question_bank.services.import_job.extract_text_blocks",
        lambda path: (_ for _ in ()).throw(ValueError("parse failed")),
    )
    real_update = database.update_document_processing

    def fail_failed_status(
        document_id: int,
        *,
        status: ProcessingStatus,
        normalized_pdf_path: Path | None = None,
        error_message: str | None = None,
    ) -> None:
        if status is ProcessingStatus.FAILED:
            raise RuntimeError("status update failed")
        real_update(
            document_id,
            status=status,
            normalized_pdf_path=normalized_pdf_path,
            error_message=error_message,
        )

    monkeypatch.setattr(database, "update_document_processing", fail_failed_status)

    with pytest.raises(ValueError, match="parse failed") as caught:
        service.run(sample_numbered_pdf, DocumentRole.QUESTION)

    assert caught.value.__notes__ == [
        "记录失败状态时发生异常: RuntimeError: status update failed"
    ]


def test_update_processing_stores_relative_normalized_path_and_rejects_escape(
    app: tuple[Database, AppPaths], tmp_path: Path
) -> None:
    database, paths = app
    source = tmp_path / "source.pdf"
    source.write_bytes(b"source")
    stored = paths.originals / "stored.pdf"
    stored.write_bytes(b"stored")
    document_id = database.insert_document(
        original_name=source.name,
        document_format=DocumentFormat.PDF,
        role=DocumentRole.QUESTION,
        content_hash="abc",
        source_path=source,
        stored_path=stored,
        status=ProcessingStatus.PENDING,
    )
    normalized = paths.derived / "normalized.pdf"
    normalized.write_bytes(b"pdf")

    database.update_document_processing(
        document_id,
        status=ProcessingStatus.COMPLETE,
        normalized_pdf_path=normalized,
    )

    with database._connection() as connection:
        raw = connection.execute(
            "SELECT normalized_pdf_path FROM documents WHERE id = ?",
            (document_id,),
        ).fetchone()[0]
    assert raw == str(Path("derived") / "normalized.pdf")
    assert database.get_document_processing(document_id)[1] == normalized.resolve()

    with pytest.raises(ValueError):
        database.update_document_processing(
            document_id,
            status=ProcessingStatus.COMPLETE,
            normalized_pdf_path=tmp_path / "outside.pdf",
        )


def _write_minimal_docx(path: Path) -> None:
    import zipfile

    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        )
        archive.writestr(
            "word/document.xml",
            '<?xml version="1.0"?><document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
        )


def _sha256(path: Path) -> str:
    import hashlib

    return hashlib.sha256(path.read_bytes()).hexdigest()
