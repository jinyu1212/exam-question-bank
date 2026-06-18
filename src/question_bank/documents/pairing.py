from collections import Counter
from difflib import SequenceMatcher
import math
from pathlib import Path
import re
import unicodedata


ROLE_WORDS = re.compile("参考答案|试题答案|答案|解析|试题|试卷|题目")
SEPARATORS = re.compile(r"[\s_\-‐-―−()\[\]{}<>（）［］｛｝〈〉《》【】〔〕〖〗〘〙〚〛〝〞〟「」『』【】]+")


def canonical_stem(name: str) -> str:
    stem = unicodedata.normalize("NFKC", Path(name).stem).lower()
    return SEPARATORS.sub("", ROLE_WORDS.sub("", stem))


def suggest_pairs(
    question_names: list[str],
    answer_names: list[str],
    threshold: float = 0.88,
) -> list[tuple[str, str, float]]:
    if not math.isfinite(threshold) or not 0 <= threshold <= 1:
        raise ValueError("threshold must be finite and between 0 and 1")

    suggestions: list[tuple[str, str, float]] = []
    for question_name in question_names:
        question_stem = canonical_stem(question_name)
        if not question_stem:
            continue
        candidates = sorted(
            (
                (
                    SequenceMatcher(None, question_stem, answer_stem).ratio(),
                    answer_name,
                )
                for answer_name in answer_names
                if (answer_stem := canonical_stem(answer_name))
            ),
            reverse=True,
        )
        if not candidates or candidates[0][0] < threshold:
            continue
        if len(candidates) > 1:
            second_score = candidates[1][0]
            if second_score >= threshold or candidates[0][0] - second_score < 0.05:
                continue
        score, answer_name = candidates[0]
        suggestions.append((question_name, answer_name, round(score, 3)))
    answer_counts = Counter(answer_name for _, answer_name, _ in suggestions)
    return [
        suggestion
        for suggestion in suggestions
        if answer_counts[suggestion[1]] == 1
    ]
