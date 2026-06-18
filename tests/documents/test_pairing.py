import pytest

from question_bank.documents.pairing import suggest_pairs


def test_suggests_only_the_matching_question_answer_pair() -> None:
    question_names = ["2025高数期末试卷.pdf", "大学物理A卷.pdf"]
    answer_names = ["2025高数期末参考答案.docx", "未知答案.pdf"]

    assert suggest_pairs(question_names, answer_names) == [
        ("2025高数期末试卷.pdf", "2025高数期末参考答案.docx", 1.0)
    ]


def test_skips_pair_when_top_answers_are_ambiguous() -> None:
    assert suggest_pairs(
        ["电路分析A试卷.pdf"],
        ["电路分析A答案.pdf", "电路分析A解析.pdf"],
    ) == []


def test_skips_empty_canonical_stems() -> None:
    assert suggest_pairs(["试卷.pdf"], ["答案.pdf"]) == []


def test_skips_pair_when_second_candidate_also_meets_threshold() -> None:
    assert suggest_pairs(
        ["abcdefghij试卷.pdf"],
        ["abcdefghij答案.pdf", "abcdefgh答案.pdf"],
    ) == []


def test_removes_all_suggestions_that_compete_for_same_answer() -> None:
    assert suggest_pairs(
        ["高等数学试卷.pdf", "高等数学题目.pdf"],
        ["高等数学答案.pdf"],
    ) == []


@pytest.mark.parametrize(
    "threshold",
    [float("nan"), float("inf"), float("-inf"), -0.01, 1.01],
)
def test_rejects_non_finite_or_out_of_range_threshold(threshold: float) -> None:
    with pytest.raises(ValueError):
        suggest_pairs(["高数试卷.pdf"], ["高数答案.pdf"], threshold=threshold)
