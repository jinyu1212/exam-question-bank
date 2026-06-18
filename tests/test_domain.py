from question_bank.domain import DocumentFormat, DocumentRole, ProcessingStatus


def test_domain_enum_values_are_stable():
    assert DocumentFormat.PDF.value == "pdf"
    assert DocumentFormat.DOCX.value == "docx"
    assert DocumentRole.QUESTION.value == "question"
    assert ProcessingStatus.PENDING.value == "pending"
