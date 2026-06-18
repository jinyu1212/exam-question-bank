from __future__ import annotations

import hashlib
import os
import shutil
import threading
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path

from question_bank.domain import (
    DocumentFormat,
    DocumentRole,
    ProcessingStatus,
)
from question_bank.paths import AppPaths
from question_bank.storage.database import Database


_IMPORT_LOCK = threading.Lock()
_CHUNK_SIZE = 1024 * 1024


class UnsupportedDocumentError(ValueError):
    pass


class DocumentSourceError(ValueError):
    pass


class InvalidDocumentError(ValueError):
    pass


class ImportIntegrityError(RuntimeError):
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
        while chunk := file.read(_CHUNK_SIZE):
            digest.update(chunk)
    return digest.hexdigest()


def _validate_source(source: Path) -> None:
    if not source.exists():
        raise DocumentSourceError(f"源文件不存在：{source}")
    if not source.is_file() or source.is_symlink():
        raise DocumentSourceError(f"源文件不是普通文件：{source}")
    try:
        with source.open("rb") as file:
            file.read(1)
    except OSError as error:
        raise DocumentSourceError(f"源文件不可读：{source}") from error


def _validate_document(path: Path, document_format: DocumentFormat) -> None:
    if document_format is DocumentFormat.PDF:
        with path.open("rb") as file:
            if file.read(5) != b"%PDF-":
                raise InvalidDocumentError("无效 PDF 文件：缺少 PDF 文件头")
        return

    try:
        with zipfile.ZipFile(path) as archive:
            names = set(archive.namelist())
    except (OSError, zipfile.BadZipFile) as error:
        raise InvalidDocumentError("无效 .docx 文件：不是有效 ZIP 文档") from error
    required_entries = {"[Content_Types].xml", "word/document.xml"}
    if not required_entries.issubset(names):
        raise InvalidDocumentError("无效 .docx 文件：缺少必要文档条目")


def _verify_stored_asset(path: Path, expected_hash: str) -> None:
    if not path.exists() or not path.is_file() or path.is_symlink():
        raise ImportIntegrityError(f"已存文档完整性检查失败：{path}")
    try:
        actual_hash = sha256_file(path)
    except OSError as error:
        raise ImportIntegrityError(
            f"已存文档完整性检查失败：无法读取 {path}"
        ) from error
    if actual_hash != expected_hash:
        raise ImportIntegrityError(f"已存文档完整性检查失败：哈希不匹配 {path}")


def _remove_empty_directory(path: Path) -> None:
    try:
        path.rmdir()
    except OSError:
        pass


class DocumentImporter:
    def __init__(self, database: Database, paths: AppPaths) -> None:
        self.database = database
        self.paths = paths

    def import_file(
        self, source: Path, role: DocumentRole
    ) -> ImportResult:
        _validate_source(source)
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

        staging_directory = self.paths.originals / ".staging"
        staging_directory.mkdir(parents=True, exist_ok=True)
        staging_path = staging_directory / f"{uuid.uuid4().hex}-{source.name}"
        try:
            shutil.copy2(source, staging_path)
            _validate_document(staging_path, document_format)
            content_hash = sha256_file(staging_path)
            return self._publish(
                source=source,
                staging_path=staging_path,
                content_hash=content_hash,
                document_format=document_format,
                role=role,
            )
        finally:
            staging_path.unlink(missing_ok=True)

    def _publish(
        self,
        *,
        source: Path,
        staging_path: Path,
        content_hash: str,
        document_format: DocumentFormat,
        role: DocumentRole,
    ) -> ImportResult:
        with _IMPORT_LOCK:
            existing = self.database.find_document_storage_by_hash(content_hash)
            if existing is not None:
                document_id, stored_path = existing
                _verify_stored_asset(stored_path, content_hash)
                return ImportResult(
                    document_id=document_id,
                    stored_path=stored_path,
                    duplicate=True,
                    document_format=document_format,
                )

            hash_directory = self.paths.originals / content_hash
            destination = hash_directory / f"{content_hash[:12]}-{source.name}"
            hash_directory.mkdir(parents=True, exist_ok=True)
            created_asset = False
            try:
                try:
                    os.link(staging_path, destination)
                    created_asset = True
                except FileExistsError:
                    _verify_stored_asset(destination, content_hash)

                try:
                    document_id = self.database.insert_document(
                        original_name=source.name,
                        document_format=document_format,
                        role=role,
                        content_hash=content_hash,
                        source_path=source,
                        stored_path=destination,
                        status=ProcessingStatus.PENDING,
                    )
                except Exception:
                    if created_asset:
                        destination.unlink(missing_ok=True)
                    raise
            except Exception:
                _remove_empty_directory(hash_directory)
                raise

            return ImportResult(
                document_id=document_id,
                stored_path=destination,
                duplicate=False,
                document_format=document_format,
            )
