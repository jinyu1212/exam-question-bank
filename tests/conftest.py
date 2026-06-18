from pathlib import Path

import fitz
import pytest


@pytest.fixture(scope="session")
def two_page_question_pdf(tmp_path_factory: pytest.TempPathFactory) -> Path:
    path = tmp_path_factory.mktemp("pdfs") / "questions.pdf"
    document = fitz.open()
    page_one = document.new_page()
    page_one.insert_text((72, 72), "1. Question one")
    page_two = document.new_page()
    page_two.insert_text((72, 72), "continued explanation")
    page_two.insert_text((72, 108), "2. Question two")
    document.save(path)
    document.close()
    return path


@pytest.fixture(scope="session")
def multiline_question_pdf(tmp_path_factory: pytest.TempPathFactory) -> Path:
    path = tmp_path_factory.mktemp("pdfs") / "multiline-questions.pdf"
    document = fitz.open()
    page = document.new_page()
    page.insert_textbox(
        fitz.Rect(72, 72, 300, 180),
        "1. Question one\ncontinued body\n2. Question two",
    )
    document.save(path)
    document.close()
    return path
