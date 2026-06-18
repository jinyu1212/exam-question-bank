from __future__ import annotations

from dataclasses import dataclass
from enum import StrEnum
from pathlib import Path


class DocumentFormat(StrEnum):
    PDF = "pdf"
    DOCX = "docx"


class DocumentRole(StrEnum):
    QUESTION = "question"
    ANSWER = "answer"
    MIXED = "mixed"
    UNKNOWN = "unknown"


class ProcessingStatus(StrEnum):
    PENDING = "pending"
    PROCESSING = "processing"
    COMPLETE = "complete"
    FAILED = "failed"


@dataclass(frozen=True)
class ImportedDocument:
    id: int
    original_name: str
    format: DocumentFormat
    role: DocumentRole
    content_hash: str
    source_path: Path
    stored_path: Path
    normalized_pdf_path: Path | None
    status: ProcessingStatus


@dataclass(frozen=True)
class TextBlock:
    page_number: int
    x0: float
    y0: float
    x1: float
    y1: float
    text: str


@dataclass(frozen=True)
class QuestionDraft:
    original_number: str
    normalized_number: str
    start_page: int
    end_page: int
    text: str
