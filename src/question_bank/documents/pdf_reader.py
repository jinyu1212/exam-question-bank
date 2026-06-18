from pathlib import Path

import fitz

from question_bank.domain import TextBlock


def extract_text_blocks(path: Path) -> list[TextBlock]:
    blocks: list[TextBlock] = []
    with fitz.open(path) as document:
        for page_index, page in enumerate(document):
            page_text = page.get_text("dict", sort=True)
            for raw_block in page_text["blocks"]:
                if raw_block.get("type") != 0:
                    continue
                for line in raw_block.get("lines", []):
                    text = "".join(span["text"] for span in line.get("spans", []))
                    cleaned_text = " ".join(text.split())
                    if cleaned_text:
                        x0, y0, x1, y1 = line["bbox"]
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
