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


@pytest.mark.parametrize(
    ("text", "expected_number"),
    [
        ("1（2） 计算极限", "1/2"),
        ("一、 3． 求导数", "一/3"),
    ],
)
def test_split_questions_accepts_optional_dot_and_chinese_prefix_spacing(
    text: str, expected_number: str
) -> None:
    questions = split_questions([TextBlock(1, 10, 10, 100, 20, text)])

    assert len(questions) == 1
    assert questions[0].normalized_number == expected_number


@pytest.mark.parametrize("text", ["2024 年试题说明", "1 计算极限"])
def test_split_questions_ignores_leading_numbers_without_complete_structure(
    text: str,
) -> None:
    assert split_questions([TextBlock(1, 10, 10, 100, 20, text)]) == []


def test_split_questions_uses_section_heading_for_repeated_question_numbers() -> None:
    blocks = [
        TextBlock(1, 10, 5, 100, 10, "数学试卷"),
        TextBlock(1, 10, 20, 100, 30, "一、选择题"),
        TextBlock(1, 10, 40, 100, 50, "1. 第一题"),
        TextBlock(1, 10, 60, 100, 70, "2. 第二题"),
        TextBlock(2, 10, 20, 100, 30, "二、计算题"),
        TextBlock(2, 10, 40, 100, 50, "1. 第一题"),
    ]

    questions = split_questions(blocks)

    assert [question.normalized_number for question in questions] == [
        "一/1",
        "一/2",
        "二/1",
    ]
    assert questions[0].text == "一、选择题\n1. 第一题"
    assert questions[1].text == "2. 第二题"
    assert questions[2].text == "二、计算题\n1. 第一题"


@pytest.mark.parametrize(
    ("text", "original_number", "normalized_number"),
    [
        ("1. (2) 计算极限", "1. (2)", "1/2"),
        ("一、3. （2） 求导数", "一、3. （2）", "一/3/2"),
    ],
)
def test_split_questions_consumes_spaced_composite_number(
    text: str, original_number: str, normalized_number: str
) -> None:
    questions = split_questions([TextBlock(1, 10, 10, 100, 20, text)])

    assert len(questions) == 1
    assert questions[0].original_number == original_number
    assert questions[0].normalized_number == normalized_number


@pytest.mark.parametrize(
    "body_text",
    ["1.25 分钟后求速度", "版本 2.10.3 已发布", "日期 2025.6.18"],
)
def test_split_questions_keeps_decimal_version_and_date_in_question_body(
    body_text: str,
) -> None:
    questions = split_questions(
        [
            TextBlock(1, 10, 10, 100, 20, "1.题干"),
            TextBlock(1, 10, 30, 100, 40, body_text),
        ]
    )

    assert len(questions) == 1
    assert questions[0].normalized_number == "1"
    assert questions[0].text == f"1.题干\n{body_text}"


@pytest.mark.parametrize("text", ["1.25 分钟后", "2.10.3", "2025.6.18"])
def test_split_questions_does_not_start_question_from_decimal_like_text(
    text: str,
) -> None:
    assert split_questions([TextBlock(1, 10, 10, 100, 20, text)]) == []


@pytest.mark.parametrize(
    ("text", "expected_number"),
    [
        ("1.题干", "1"),
        ("1. 题干", "1"),
        ("1（2）题干", "1/2"),
        ("一、3.（2）题干", "一/3/2"),
    ],
)
def test_split_questions_preserves_supported_number_forms_without_spaces(
    text: str, expected_number: str
) -> None:
    questions = split_questions([TextBlock(1, 10, 10, 100, 20, text)])

    assert len(questions) == 1
    assert questions[0].normalized_number == expected_number
