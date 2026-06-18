import re
import unicodedata
from collections.abc import Iterable

from question_bank.domain import QuestionDraft, TextBlock


_CHINESE_NUMBER = "一二三四五六七八九十百千万"
PREFIX = re.compile(
    rf"^\s*(?P<number>(?:[{_CHINESE_NUMBER}]+[、.．]\s*)?\d+"
    rf"(?:[.、．](?!\d)(?:\s*[（(]\d+[）)])?|[（(]\d+[）)]))(?!\d)"
)
SECTION_PREFIX = re.compile(
    rf"^\s*(?P<number>[{_CHINESE_NUMBER}]+)[、.．]\s*(?!\d)(?P<title>\S.*)$"
)


def normalize_number(number: str) -> str:
    normalized = unicodedata.normalize("NFKC", number).strip()
    normalized = re.sub(r"\s*([.、()])\s*", r"\1", normalized)
    normalized = re.sub(r"[.、]+$", "", normalized)
    normalized = re.sub(
        rf"^([{_CHINESE_NUMBER}]+)[、.]+\s*(?=\d)", r"\1/", normalized
    )
    normalized = re.sub(r"[.、]*\((\d+)\)$", r"/\1", normalized)
    return normalized


def split_questions(blocks: Iterable[TextBlock]) -> list[QuestionDraft]:
    questions: list[QuestionDraft] = []
    original_number: str | None = None
    normalized_number = ""
    start_page = 0
    end_page = 0
    text_parts: list[str] = []
    section_number: str | None = None
    section_heading: TextBlock | None = None

    def flush() -> None:
        if original_number is not None:
            questions.append(
                QuestionDraft(
                    original_number=original_number,
                    normalized_number=normalized_number,
                    start_page=start_page,
                    end_page=end_page,
                    text="\n".join(text_parts),
                )
            )

    for block in sorted(blocks, key=lambda item: (item.page_number, item.y0, item.x0)):
        section_match = SECTION_PREFIX.match(block.text)
        if section_match:
            flush()
            original_number = None
            text_parts = []
            section_number = unicodedata.normalize(
                "NFKC", section_match.group("number")
            )
            section_heading = block
            continue

        match = PREFIX.match(block.text)
        if match:
            flush()
            original_number = match.group("number")
            normalized_number = normalize_number(original_number)
            if section_number and not re.match(
                rf"^[{_CHINESE_NUMBER}]", normalized_number
            ):
                normalized_number = f"{section_number}/{normalized_number}"
            start_page = (
                section_heading.page_number if section_heading else block.page_number
            )
            end_page = block.page_number
            text_parts = (
                [section_heading.text, block.text]
                if section_heading
                else [block.text]
            )
            section_heading = None
        elif original_number is not None:
            text_parts.append(block.text)
            end_page = block.page_number

    flush()
    return questions
