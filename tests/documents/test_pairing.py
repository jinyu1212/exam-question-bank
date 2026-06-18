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
