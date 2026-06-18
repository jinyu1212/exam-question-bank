from pathlib import Path

from question_bank.documents.pdf_reader import extract_text_blocks


def test_extract_text_blocks_reads_sorted_text_with_one_based_pages(
    two_page_question_pdf: Path,
) -> None:
    blocks = extract_text_blocks(two_page_question_pdf)

    assert [block.page_number for block in blocks] == [1, 2, 2]
    assert blocks[0].text == "1. Question one"
    assert blocks[1].text == "continued explanation"
    assert blocks[2].text == "2. Question two"
    assert all(block.x0 < block.x1 and block.y0 < block.y1 for block in blocks)
