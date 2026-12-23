"""Reading order, paragraphs, headings and page furniture of generated PDFs."""

from pathlib import Path

import pymupdf

from pdf_docx_to_markdown import convert_document_to_markdown

FIRST = (
    "The committee reviewed the maintenance programme and agreed that the older equipment "
    "should be replaced before the winter season begins in the northern region."
)
SECOND = (
    "Funding is confirmed for the first phase only, and the remaining phases depend on the "
    "results of an inspection that an independent contractor will carry out."
)


def _wrap(text: str, width: float, size: float = 10) -> list[str]:
    lines = [""]
    for word in text.split():
        longer = f"{lines[-1]} {word}".strip()
        if pymupdf.get_text_length(longer, fontsize=size) <= width:
            lines[-1] = longer
        else:
            lines.append(word)
    return lines


def _write(page, lines: list[str], x: float, y: float, size: float = 10, pitch: float = 12) -> float:
    for line in lines:
        page.insert_text((x, y), line, fontsize=size)
        y += pitch
    return y


def _convert(pdf, tmp_path: Path) -> str:
    source = tmp_path / "source.pdf"
    pdf.save(source)
    result = convert_document_to_markdown(source, tmp_path / "out")
    assert result is not None
    return Path(result).read_text(encoding="utf-8").split("---\n\n", 1)[1]


def _body(markdown: str) -> str:
    return markdown.removeprefix("<!-- Page 1 -->\n\n")


def test_paragraphs_separated_by_space(tmp_path: Path):
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        y = _write(page, _wrap(FIRST, 300), 72, 100)
        _write(page, _wrap(SECOND, 300), 72, y + 8)
        assert _body(_convert(pdf, tmp_path)) == f"{FIRST}\n\n{SECOND}"


def test_paragraphs_separated_by_indentation(tmp_path: Path):
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        y = 100.0
        for text in (FIRST, SECOND, FIRST):
            first, *rest = _wrap(text, 300)
            y = _write(page, [first], 84, y)
            y = _write(page, rest, 72, y)
        assert _body(_convert(pdf, tmp_path)) == f"{FIRST}\n\n{SECOND}\n\n{FIRST}"


def test_short_lines_and_list_items_stay_apart(tmp_path: Path):
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        y = _write(page, _wrap(FIRST, 300), 72, 100)
        y = _write(page, ["Jane Smith", "Main Street 5", "1. Replace the pump", "2. Close the ticket"], 72, y + 8)
        body = _body(_convert(pdf, tmp_path))
        assert body.endswith("\n\nJane Smith\n\nMain Street 5\n\n1. Replace the pump\n\n2. Close the ticket")


def test_hyphenated_word_is_mended(tmp_path: Path):
    lines = ["The report describes the instal-", "lation of the pumps in detail."]
    with pymupdf.open() as pdf:
        _write(pdf.new_page(), lines, 72, 100)
        assert _body(_convert(pdf, tmp_path)) == "The report describes the installation of the pumps in detail."


def test_wrapped_heading_is_one_heading(tmp_path: Path):
    title = "Findings from the independent inspection of the regional pumping stations"
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        lines = _wrap(title, 300, size=18)
        assert len(lines) > 1
        y = _write(page, lines, 72, 100, size=18, pitch=22)
        y = _write(page, _wrap(FIRST, 300), 72, y + 10)
        y = _write(page, ["Budget"], 72, y + 20, size=18, pitch=22)
        y = _write(page, ["Schedule"], 72, y, size=18, pitch=22)
        _write(page, _wrap(SECOND, 300), 72, y + 10)
        assert _body(_convert(pdf, tmp_path)) == (
            f"# {title}\n\n{FIRST}\n\n# Budget\n\n# Schedule\n\n{SECOND}"
        )


def test_page_number_footers_are_removed(tmp_path: Path):
    with pymupdf.open() as pdf:
        for number in range(1, 5):
            page = pdf.new_page()
            page.insert_text((72, 200), f"Page {number} of 4 is quoted in the text.")
            page.insert_text((72, page.rect.height - 30), f"Internal report    Page {number} of 4")
            page.insert_text((300, 30), str(number))
        markdown = _convert(pdf, tmp_path)
    assert "Internal report" not in markdown
    assert markdown.count("is quoted in the text") == 4
    assert markdown.startswith("<!-- Page 1 -->\n\nPage 1 of 4 is quoted in the text.\n\n---")


def test_numbered_headings_at_the_page_top_are_kept(tmp_path: Path):
    with pymupdf.open() as pdf:
        for number in range(1, 5):
            page = pdf.new_page()
            page.insert_text((72, 40), f"Chapter {number}", fontsize=20)
            _write(page, _wrap(FIRST, 300), 72, 100)
        assert _convert(pdf, tmp_path).count("# Chapter") == 4


def test_two_columns_are_read_one_after_the_other(tmp_path: Path):
    left = " ".join([FIRST, SECOND])
    right = " ".join([SECOND, FIRST])
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        _write(page, ["A title across both columns of the page"], 150, 80, size=16)
        _write(page, _wrap(left, 220), 72, 120)
        _write(page, _wrap(right, 220), 312, 124)
        _write(page, _wrap(f"Summary. {FIRST}", 460), 72, 400)
        assert _body(_convert(pdf, tmp_path)) == (
            f"# A title across both columns of the page\n\n{left}\n\n{right}\n\nSummary. {FIRST}"
        )


def test_table_without_lines_keeps_its_rows(tmp_path: Path):
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        for index in range(8):
            page.insert_text((72, 100 + 14 * index), f"Item number {index} of the list", fontsize=10)
            page.insert_text((320, 100 + 14 * index), f"{index}000 EUR", fontsize=10)
        assert "Item number 3 of the list 3000 EUR\n" in _convert(pdf, tmp_path)


def test_closely_spaced_words_are_not_glued(tmp_path: Path):
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        x = 72.0
        for word in ("words", "set", "close", "together"):
            page.insert_text((x, 100), word, fontsize=10)
            x += pymupdf.get_text_length(word, fontsize=10) + 2.2
        assert _body(_convert(pdf, tmp_path)) == "words set close together"


def test_rotated_margin_text_does_not_cut_into_the_page(tmp_path: Path):
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        _write(page, _wrap(FIRST, 300), 72, 100)
        page.insert_text((30, 200), "Archive copy 2026", fontsize=14, rotate=90)
        page.insert_text((580, 100), "Read downwards", fontsize=14, rotate=270)
        assert _body(_convert(pdf, tmp_path)) == f"{FIRST}\n\nArchive copy 2026\n\nRead downwards"
