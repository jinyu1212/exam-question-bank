import pytest

from question_bank.documents.splitter import normalize_number, split_questions
from question_bank.domain import TextBlock


@pytest.mark.parametrize(
    ("number", "expected"),
    [
        ("１．", "1"),
        ("一、3．", "一/3"),
        ("1．（2）", "1/2"),
    ],
)
def test_normalize_number(number: str, expected: str) -> None:
    assert normalize_number(number) == expected


def test_split_questions_keeps_continuation_across_pages() -> None:
    blocks = [
        TextBlock(2, 10, 40, 100, 50, "2. 求导数"),
        TextBlock(1, 10, 10, 100, 20, "1. 求函数极限"),
        TextBlock(2, 10, 10, 100, 20, "并说明理由"),
    ]

    questions = split_questions(blocks)

    assert len(questions) == 2
    assert questions[0].original_number == "1."
    assert questions[0].normalized_number == "1"
    assert (questions[0].start_page, questions[0].end_page) == (1, 2)
    assert questions[0].text == "1. 求函数极限\n并说明理由"
    assert questions[1].original_number == "2."
    assert questions[1].normalized_number == "2"
    assert (questions[1].start_page, questions[1].end_page) == (2, 2)
    assert questions[1].text == "2. 求导数"
