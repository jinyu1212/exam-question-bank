from pathlib import Path

import fitz

from question_bank.domain import TextBlock


def extract_text_blocks(path: Path) -> list[TextBlock]:
    blocks: list[TextBlock] = []
    with fitz.open(path) as document:
        for page_index, page in enumerate(document):
            for x0, y0, x1, y1, text, *_ in page.get_text("blocks", sort=True):
                cleaned_text = " ".join(text.split())
                if cleaned_text:
                    blocks.append(
                        TextBlock(
                            page_number=page_index + 1,
                            x0=x0,
                            y0=y0,
                            x1=x1,
                            y1=y1,
                            text=cleaned_text,
                        )
                    )
    return blocks
