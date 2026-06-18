from dataclasses import FrozenInstanceError
from pathlib import Path

import pytest

from question_bank.domain import (
    DocumentFormat,
    DocumentRole,
    ImportedDocument,
    ProcessingStatus,
    QuestionDraft,
    TextBlock,
)


def test_domain_enum_values_are_stable():
    assert {member.name: member.value for member in DocumentFormat} == {
        "PDF": "pdf",
        "DOCX": "docx",
    }
    assert {member.name: member.value for member in DocumentRole} == {
        "QUESTION": "question",
        "ANSWER": "answer",
        "MIXED": "mixed",
        "UNKNOWN": "unknown",
    }
    assert {member.name: member.value for member in ProcessingStatus} == {
        "PENDING": "pending",
        "PROCESSING": "processing",
        "COMPLETE": "complete",
        "FAILED": "failed",
    }


@pytest.mark.parametrize(
    ("instance", "field", "new_value"),
    [
        (
            ImportedDocument(
                id=1,
                original_name="questions.pdf",
                format=DocumentFormat.PDF,
                role=DocumentRole.QUESTION,
                content_hash="abc123",
                source_path=Path("source/questions.pdf"),
                stored_path=Path("originals/questions.pdf"),
                normalized_pdf_path=None,
                status=ProcessingStatus.PENDING,
            ),
            "status",
            ProcessingStatus.COMPLETE,
        ),
        (TextBlock(1, 0.0, 1.0, 2.0, 3.0, "Question text"), "text", "Changed"),
        (QuestionDraft("1", "1", 1, 2, "Question text"), "text", "Changed"),
    ],
)
def test_domain_dataclasses_are_frozen(instance, field, new_value):
    with pytest.raises(FrozenInstanceError):
        setattr(instance, field, new_value)
