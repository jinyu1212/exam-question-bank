import shutil
import sys
import zipfile
from pathlib import Path

import fitz
import pytest

from question_bank.documents.converters import LibreOfficeConverter, WordComConverter


CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"""

PACKAGE_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""

DOCUMENT_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>DOCX conversion smoke test</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="4320"/><w:gridCol w:w="4320"/></w:tblGrid>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Left cell</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Right cell</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>
"""


def write_minimal_docx(path: Path) -> None:
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", CONTENT_TYPES)
        archive.writestr("_rels/.rels", PACKAGE_RELS)
        archive.writestr("word/document.xml", DOCUMENT_XML)


def assert_valid_pdf(path: Path) -> None:
    assert path.read_bytes().startswith(b"%PDF-")
    with fitz.open(path) as document:
        assert document.page_count >= 1


def assert_no_conversion_residue(directory: Path) -> None:
    assert not [
        path
        for path in directory.iterdir()
        if path.name.startswith((".libreoffice-", ".word-"))
    ]


@pytest.mark.skipif(sys.platform != "win32", reason="Word COM requires Windows")
def test_word_com_converts_real_minimal_docx(tmp_path: Path) -> None:
    try:
        import winreg

        winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID")
        import win32com.client  # noqa: F401
    except (ImportError, OSError):
        pytest.skip("Microsoft Word COM is not registered")

    source = tmp_path / "word-smoke.docx"
    destination = tmp_path / "word-smoke.pdf"
    write_minimal_docx(source)

    assert WordComConverter(timeout=60).convert(source, destination)
    assert_valid_pdf(destination)
    assert_no_conversion_residue(tmp_path)


def test_libreoffice_converts_real_minimal_docx(tmp_path: Path) -> None:
    executable = shutil.which("soffice")
    if executable is None:
        pytest.skip("LibreOffice soffice is not available on PATH")

    source = tmp_path / "libreoffice-smoke.docx"
    destination = tmp_path / "libreoffice-smoke.pdf"
    write_minimal_docx(source)

    assert LibreOfficeConverter(executable=executable).convert(source, destination)
    assert_valid_pdf(destination)
    assert_no_conversion_residue(tmp_path)
