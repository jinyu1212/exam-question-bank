from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from question_bank.documents.converters import (
    ChainedDocxConverter,
    Converter,
    LibreOfficeConverter,
    WordComConverter,
)
from question_bank.documents.importer import DocumentImporter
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


class ImportJobService:
    def __init__(
        self, database: Database, paths: AppPaths, converter: Converter
    ) -> None:
        self.database = database
        self.paths = paths
        self.converter = converter

    @classmethod
    def default(cls, database: Database, paths: AppPaths) -> "ImportJobService":
        return cls(
            database,
            paths,
            ChainedDocxConverter(WordComConverter(), LibreOfficeConverter()),
        )

    def run(self, source: Path, role: DocumentRole) -> ImportJobResult:
        imported = DocumentImporter(self.database, self.paths).import_file(source, role)
        if imported.duplicate:
            return ImportJobResult(
                document_id=imported.document_id,
                question_count=len(
                    self.database.list_questions(imported.document_id)
                ),
                duplicate=True,
            )

        document_id = imported.document_id
        try:
            self.database.update_document_processing(
                document_id, status=ProcessingStatus.PROCESSING
            )
            normalized_pdf_path = imported.stored_path
            if imported.document_format is DocumentFormat.DOCX:
                normalized_pdf_path = self.paths.derived / f"{document_id}.pdf"
                self.converter.convert(imported.stored_path, normalized_pdf_path)

            questions = split_questions(extract_text_blocks(normalized_pdf_path))
            if not questions:
                raise ValueError("未识别到规范题号")
            self.database.replace_questions(document_id, questions)
            self.database.update_document_processing(
                document_id,
                status=ProcessingStatus.COMPLETE,
                normalized_pdf_path=normalized_pdf_path,
            )
            return ImportJobResult(document_id, len(questions), False)
        except BaseException as error:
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
            raise
