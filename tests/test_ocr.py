"""OCR fallback, with a stand-in that has the command line of the OCR converter."""

import logging
from pathlib import Path

import pymupdf
import pytest

from pdf_docx_to_markdown import ConversionConfig, convert_document_to_markdown
from pdf_docx_to_markdown.cli import main

OCR_SCRIPT = """
import sys
from pathlib import Path
option, inputs, outputs = sys.argv[1:]
assert option == "--pdf-ocr"
Path(outputs).mkdir()
for page in Path(inputs).iterdir():
    print("reading", page.name)
    if page.stem == "page_3":
        continue
    text = "" if page.stem == "page_4" else f"<!-- image -->\\n\\nText of {page.stem}"
    Path(outputs, page.stem + ".md").write_text(text, encoding="utf-8")
sys.exit(1)
"""


@pytest.fixture
def ocr_dir(tmp_path: Path) -> Path:
    folder = tmp_path / "ocr tool"
    folder.mkdir()
    (folder / "convert_to_markdown.py").write_text(OCR_SCRIPT, encoding="utf-8")
    return folder


@pytest.fixture
def scan(tmp_path: Path) -> Path:
    """A document with text on page 2 and scans on pages 1, 3 and 4."""
    image = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 50, 50), False)
    image.clear_with(200)
    path = tmp_path / "scan.pdf"
    with pymupdf.open() as pdf:
        for number in range(1, 5):
            page = pdf.new_page()
            if number == 2:
                page.insert_text((72, 100), "Digital text")
            else:
                page.insert_image(page.rect, stream=image.tobytes("png"))
        pdf.save(path)
    return path


def test_scanned_pages_are_read_with_ocr(tmp_path: Path, scan: Path, ocr_dir: Path):
    skipped: list[str] = []
    config = ConversionConfig(ocr_dir=ocr_dir)
    result = convert_document_to_markdown(scan, tmp_path / "out", config, skipped)

    assert result is not None
    pages = Path(result).read_text(encoding="utf-8").split("\n\n---\n\n")
    assert pages[0].endswith(
        "<!-- Page 1, text read with OCR -->\n\n![Image](scan_images/page1_img1.png)\n\nText of page_1"
    )
    assert pages[1] == "<!-- Page 2 -->\n\nDigital text"
    assert pages[2] == "<!-- Page 3 -->\n\n![Image](scan_images/page3_img1.png)"
    assert skipped == ["Page 3: scanned, OCR failed", "Page 4: scanned, OCR found no text"]


def test_without_ocr_the_report_names_the_option(tmp_path: Path, scan: Path, caplog):
    skipped: list[str] = []
    with pymupdf.open(scan) as pdf:
        pdf.delete_page(1)
        pdf.save(tmp_path / "all.pdf")
    with caplog.at_level(logging.WARNING):
        convert_document_to_markdown(tmp_path / "all.pdf", tmp_path / "out", skipped=skipped)
    assert skipped == ["Pages 1-3: scanned, no text to extract"]
    assert "--ocr-dir" in caplog.text


def test_quiet_mode_hides_ocr_output(tmp_path: Path, scan: Path, ocr_dir: Path, capfd):
    assert main([str(scan), "-q", "-o", str(tmp_path / "out"), "--ocr-dir", str(ocr_dir)]) == 0
    assert "reading" not in capfd.readouterr().out


def test_wrong_ocr_folder_is_refused(tmp_path: Path, scan: Path, capsys):
    with pytest.raises(SystemExit) as error:
        main([str(scan), "--ocr-dir", str(tmp_path)])
    assert error.value.code == 2
    assert "no pdf-image-ocr-to-markdown copy" in capsys.readouterr().err
