import base64
from io import BytesIO
import shutil
import sys
from pathlib import Path

import fitz
import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Inches

from question_bank.documents.converters import (
    ChainedDocxConverter,
    LibreOfficeConverter,
    WordComConverter,
)
from question_bank.domain import DocumentRole, ProcessingStatus
from question_bank.paths import AppPaths
from question_bank.services.import_job import DocxConversionChain, ImportJobService
from question_bank.storage.database import Database


SMOKE_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


def write_question_docx(path: Path) -> None:
    document = Document()
    document.add_paragraph("1. Question one")

    formula_paragraph = document.add_paragraph()
    formula = OxmlElement("m:oMath")
    for token in ("x", "+", "1"):
        math_run = OxmlElement("m:r")
        math_text = OxmlElement("m:t")
        math_text.text = token
        math_run.append(math_text)
        formula.append(math_run)
    formula_paragraph._p.append(formula)

    table = document.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "Left cell"
    table.cell(0, 1).text = "Right cell"
    document.add_picture(BytesIO(SMOKE_PNG), width=Inches(0.5))
    document.add_page_break()
    document.add_paragraph("2. Question two")
    document.save(path)


def assert_valid_pdf(path: Path) -> None:
    assert path.read_bytes().startswith(b"%PDF-")
    with fitz.open(path) as document:
        assert document.page_count >= 1


def assert_no_conversion_residue(directory: Path) -> None:
    assert not [
        path
        for path in directory.iterdir()
        if path.name.startswith((".libreoffice-", ".word-"))
    ]


class UnavailableConverter:
    def convert(self, source: Path, destination: Path) -> bool:
        return False


def run_full_import(
    tmp_path: Path, converter: DocxConversionChain, engine_name: str
) -> None:
    source = tmp_path / f"{engine_name}-full-chain.docx"
    write_question_docx(source)
    paths = AppPaths.create(tmp_path / f"{engine_name}-data")
    database = Database(paths.database)
    database.initialize()
    service = ImportJobService(database, paths, converter)

    result = service.run(source, DocumentRole.QUESTION)
    status, normalized_pdf, error_message = database.get_document_processing(
        result.document_id
    )

    assert status is ProcessingStatus.COMPLETE
    assert error_message is None
    assert normalized_pdf is not None
    assert_valid_pdf(normalized_pdf)
    questions = database.list_questions(result.document_id)
    assert result.question_count == len(questions) >= 2
    assert {"1", "2"}.issubset(
        {question.normalized_number for question in questions}
    )
    assert len(Database(paths.database).list_questions(result.document_id)) == len(
        questions
    )
    assert_no_conversion_residue(paths.derived)


@pytest.mark.skipif(sys.platform != "win32", reason="Word COM requires Windows")
def test_word_com_converts_real_question_docx(tmp_path: Path) -> None:
    try:
        import winreg

        winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID")
        import win32com.client  # noqa: F401
    except (ImportError, OSError):
        pytest.skip("Microsoft Word COM is not registered")

    source = tmp_path / "word-smoke.docx"
    destination = tmp_path / "word-smoke.pdf"
    write_question_docx(source)

    assert WordComConverter(timeout=60).convert(source, destination)
    assert_valid_pdf(destination)
    assert_no_conversion_residue(tmp_path)


def test_libreoffice_converts_real_question_docx(tmp_path: Path) -> None:
    executable = shutil.which("soffice")
    if executable is None:
        pytest.skip("LibreOffice soffice is not available on PATH")

    source = tmp_path / "libreoffice-smoke.docx"
    destination = tmp_path / "libreoffice-smoke.pdf"
    write_question_docx(source)

    assert LibreOfficeConverter(executable=executable).convert(source, destination)
    assert_valid_pdf(destination)
    assert_no_conversion_residue(tmp_path)


@pytest.mark.skipif(sys.platform != "win32", reason="Word COM requires Windows")
def test_word_com_full_docx_import_persists_split_questions(tmp_path: Path) -> None:
    try:
        import winreg

        winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID")
        import win32com.client  # noqa: F401
    except (ImportError, OSError):
        pytest.skip("Microsoft Word COM is not registered")

    converter = ChainedDocxConverter(
        WordComConverter(timeout=60), UnavailableConverter()
    )
    run_full_import(tmp_path, converter, "word")


def test_libreoffice_full_docx_import_persists_split_questions(
    tmp_path: Path,
) -> None:
    executable = shutil.which("soffice")
    if executable is None:
        pytest.skip("LibreOffice soffice is not available on PATH")

    converter = ChainedDocxConverter(
        LibreOfficeConverter(executable=executable), UnavailableConverter()
    )
    run_full_import(tmp_path, converter, "libreoffice")
