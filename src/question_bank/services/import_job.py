from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Protocol

from filelock import FileLock, Timeout as FileLockTimeout

from question_bank.documents.converters import (
    ChainedDocxConverter,
    ConversionError,
    LibreOfficeConverter,
    WordComConverter,
)
from question_bank.documents.importer import DocumentImporter, ImportResult
from question_bank.documents.pdf_reader import extract_text_blocks
from question_bank.documents.splitter import split_questions
from question_bank.domain import DocumentFormat, DocumentRole, ProcessingStatus
from question_bank.paths import AppPaths
from question_bank.storage.database import Database


@dataclass(frozen=True)
class ImportJobResult:
    document_id: int
    question_count: int
    duplicate: bool


class DocxConversionChain(Protocol):
    def convert(self, source: Path, destination: Path) -> str: ...


class ImportJobLockError(RuntimeError):
    pass


class ImportJobLockTimeoutError(ImportJobLockError):
    pass


class ImportJobService:
    def __init__(
        self,
        database: Database,
        paths: AppPaths,
        converter: DocxConversionChain,
    ) -> None:
        self.database = database
        self.paths = paths
        self.converter = converter

    @classmethod
    def default(cls, database: Database, paths: AppPaths) -> "ImportJobService":
        return cls(
            database,
            paths,
            ChainedDocxConverter(
                WordComConverter(
                    lock_path=paths.derived / ".word-conversion.lock"
                ),
                LibreOfficeConverter(),
            ),
        )

    def run(self, source: Path, role: DocumentRole) -> ImportJobResult:
        imported = DocumentImporter(self.database, self.paths).import_file(source, role)
        document_id = imported.document_id
        lock_directory = self.paths.root / ".jobs"
        try:
            lock_directory.mkdir(parents=True, exist_ok=True)
            lock = FileLock(
                lock_directory / f"{document_id}.lock", timeout=60
            )
        except OSError as error:
            raise ImportJobLockError(
                f"文档 {document_id} 处理锁失败"
            ) from error
        try:
            lock_context = lock.acquire(timeout=60)
        except FileLockTimeout as error:
            raise ImportJobLockTimeoutError(
                f"文档 {document_id} 处理锁超时"
            ) from error
        except OSError as error:
            raise ImportJobLockError(
                f"文档 {document_id} 处理锁失败"
            ) from error
        with lock_context:
            return self._run_locked(imported)

    def _run_locked(self, imported: ImportResult) -> ImportJobResult:
        document_id = imported.document_id
        status, _, _ = self.database.get_document_processing(document_id)
        existing_count = len(self.database.list_questions(document_id))
        if status is ProcessingStatus.COMPLETE and existing_count > 0:
            return ImportJobResult(document_id, existing_count, True)

        owns_processing = False
        try:
            self.database.update_document_processing(
                document_id, status=ProcessingStatus.PROCESSING
            )
            owns_processing = True
            normalized_pdf_path = imported.stored_path
            if imported.document_format is DocumentFormat.DOCX:
                normalized_pdf_path = self.paths.derived / f"{document_id}.pdf"
                conversion_method = self.converter.convert(
                    imported.stored_path, normalized_pdf_path
                )
                if conversion_method not in {"primary", "fallback"}:
                    raise ConversionError(
                        "DOCX converter returned invalid result: "
                        f"{conversion_method!r}"
                    )

            questions = split_questions(extract_text_blocks(normalized_pdf_path))
            if not questions:
                raise ValueError("未识别到规范题号")
            self.database.replace_questions_and_complete(
                document_id,
                questions,
                normalized_pdf_path,
            )
            return ImportJobResult(
                document_id, len(questions), imported.duplicate
            )
        except BaseException as error:
            if owns_processing:
                self._record_failure(document_id, error)
            raise

    def _record_failure(self, document_id: int, error: BaseException) -> None:
        try:
            self.database.update_document_processing(
                document_id,
                status=ProcessingStatus.FAILED,
                error_message=str(error),
            )
        except BaseException as status_error:
            error.add_note(
                "记录失败状态时发生异常: "
                f"{type(status_error).__name__}: {status_error}"
            )
