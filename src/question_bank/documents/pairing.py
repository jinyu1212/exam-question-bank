from difflib import SequenceMatcher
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
    suggestions: list[tuple[str, str, float]] = []
    for question_name in question_names:
        question_stem = canonical_stem(question_name)
        candidates = sorted(
            (
                (
                    SequenceMatcher(None, question_stem, canonical_stem(answer_name)).ratio(),
                    answer_name,
                )
                for answer_name in answer_names
            ),
            reverse=True,
        )
        if not candidates or candidates[0][0] < threshold:
            continue
        if len(candidates) > 1 and candidates[0][0] - candidates[1][0] < 0.05:
            continue
        score, answer_name = candidates[0]
        suggestions.append((question_name, answer_name, round(score, 3)))
    return suggestions
