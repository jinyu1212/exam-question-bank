from __future__ import annotations

import hashlib
import shutil
from dataclasses import dataclass
from pathlib import Path

from question_bank.domain import (
    DocumentFormat,
    DocumentRole,
    ProcessingStatus,
)
from question_bank.paths import AppPaths
from question_bank.storage.database import Database


class UnsupportedDocumentError(ValueError):
    pass


@dataclass(frozen=True)
class ImportResult:
    document_id: int
    stored_path: Path
    duplicate: bool
    document_format: DocumentFormat


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as file:
        while chunk := file.read(1024 * 1024):
            digest.update(chunk)
    return digest.hexdigest()


class DocumentImporter:
    def __init__(self, database: Database, paths: AppPaths) -> None:
        self.database = database
        self.paths = paths

    def import_file(
        self, source: Path, role: DocumentRole
    ) -> ImportResult:
        formats = {
            ".pdf": DocumentFormat.PDF,
            ".docx": DocumentFormat.DOCX,
        }
        try:
            document_format = formats[source.suffix.lower()]
        except KeyError as error:
            raise UnsupportedDocumentError(
                "仅支持 PDF 和 .docx 文件"
            ) from error

        content_hash = sha256_file(source)
        existing = self.database.find_document_storage_by_hash(content_hash)
        if existing is not None:
            document_id, stored_path = existing
            return ImportResult(
                document_id=document_id,
                stored_path=stored_path,
                duplicate=True,
                document_format=document_format,
            )

        destination = (
            self.paths.originals / f"{content_hash[:12]}-{source.name}"
        )
        temporary = destination.with_suffix(destination.suffix + ".part")
        shutil.copy2(source, temporary)
        temporary.replace(destination)
        document_id = self.database.insert_document(
            original_name=source.name,
            document_format=document_format,
            role=role,
            content_hash=content_hash,
            source_path=source,
            stored_path=destination,
            status=ProcessingStatus.PENDING,
        )
        return ImportResult(
            document_id=document_id,
            stored_path=destination,
            duplicate=False,
            document_format=document_format,
        )
