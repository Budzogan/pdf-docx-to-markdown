"""Tests for helper / utility functions ."""

from pathlib import Path

import pdfplumber
import pymupdf

from pdf_docx_to_markdown import ConversionConfig
from pdf_docx_to_markdown.docx import _image_extension
from pdf_docx_to_markdown.pdf import (
    _detect_page_numbers,
    _detect_repeating_lines,
    _group_lines,
    _heading_level,
    _join_lines,
    _PdfLine,
    _read_pdf_page,
    _table_to_markdown,
    _unique_image_xrefs,
)
from pdf_docx_to_markdown.shared import _escape_markdown_cell


class TestEscapeMarkdownCell:
    def test_none_returns_empty(self):
        assert _escape_markdown_cell(None) == ""

    def test_plain_text_unchanged(self):
        assert _escape_markdown_cell("hello world") == "hello world"

    def test_pipe_escaped(self):
        assert _escape_markdown_cell("a|b") == "a\\|b"

    def test_backslash_escaped(self):
        assert _escape_markdown_cell("a\\b") == "a\\\\b"

    def test_newline_becomes_br(self):
        assert _escape_markdown_cell("line1\nline2") == "line1<br>line2"

    def test_crlf_becomes_br(self):
        assert _escape_markdown_cell("line1\r\nline2") == "line1<br>line2"

    def test_whitespace_stripped(self):
        assert _escape_markdown_cell("  spaced  ") == "spaced"

    def test_integer_input(self):
        assert _escape_markdown_cell(42) == "42"


class TestTableToMarkdown:
    def test_empty_table(self):
        assert _table_to_markdown([]) == ""
        assert _table_to_markdown(None) == ""

    def test_header_only(self):
        result = _table_to_markdown([["A", "B"]])
        lines = result.split("\n")
        assert lines[0] == "| A | B |"
        assert lines[1] == "| --- | --- |"
        assert len(lines) == 2

    def test_header_and_rows(self):
        result = _table_to_markdown([["Name", "Age"], ["Alice", "30"], ["Bob", "25"]])
        lines = result.split("\n")
        assert len(lines) == 4
        assert "Alice" in lines[2]
        assert "Bob" in lines[3]

    def test_short_row_padded(self):
        result = _table_to_markdown([["A", "B", "C"], ["x"]])
        lines = result.split("\n")
        assert lines[2].count("|") == lines[0].count("|")

    def test_long_rows_preserve_extra_cells(self):
        result = _table_to_markdown([["A"], ["x", "y"]])
        assert result.splitlines() == ["| A |  |", "| --- | --- |", "| x | y |"]

    def test_none_cells_handled(self):
        result = _table_to_markdown([["A", None], [None, "B"]])
        assert "| A |  |" in result
        assert "|  | B |" in result

    def test_special_chars_escaped(self):
        result = _table_to_markdown([["H"], ["a|b"]])
        assert "a\\|b" in result


class TestImageExtension:
    def test_jpeg(self):
        assert _image_extension("image/jpeg") == "jpg"

    def test_png(self):
        assert _image_extension("image/png") == "png"

    def test_svg(self):
        assert _image_extension("image/svg+xml") == "svg"

    def test_emf_skipped(self):
        assert _image_extension("image/x-emf") is None
        assert _image_extension("image/x-wmf") is None

    def test_unknown_skipped(self):
        assert _image_extension("application/octet-stream") is None


def _word(text: str, x0: float, top: float, size: float = 10) -> dict:
    return {
        "text": text, "x0": x0, "x1": x0 + 0.5 * size * len(text),
        "top": top, "bottom": top + size, "size": size,
    }


def _heading(line: _PdfLine, body: int) -> int:
    return _heading_level(line, body, ConversionConfig())


class TestPdfLines:
    def test_words_sorted_by_x(self):
        [line] = _group_lines([_word("World", 200, 72), _word("Hello", 72, 72)])
        assert line.text == "Hello World"

    def test_superscript_and_subscript_join_their_line(self):
        lines = _group_lines([
            _word("2", 77, 68, size=6), _word("x", 72, 70), _word("i", 77, 77, size=6),
            _word("next", 72, 82),
        ])
        assert [line.text for line in lines] == ["x2i", "next"]

    def test_only_larger_text_is_a_heading(self):
        body = _PdfLine([_word("1. This is a normal numbered paragraph", 72, 72)])
        assert _heading(body, 10) == 0
        assert _heading(_PdfLine([_word("Overview", 72, 72, size=18)]), 10) == 1


class TestJoinLines:
    def test_hyphen_added_at_the_line_end_is_removed(self):
        assert _join_lines(["the instal-", "lation of", "pumps"], set()) == "the installation of pumps"

    def test_hyphen_that_belongs_to_the_word_is_kept(self):
        assert _join_lines(["a well-", "known unit"], {"well-known"}) == "a well-known unit"
        assert _join_lines(["a full-", "time job"], {"full", "time"}) == "a full-time job"
        assert _join_lines(["from left-", "to-right"], set()) == "from left-to-right"
        assert _join_lines(["in 2019-", "2020"], set()) == "in 2019-2020"
        assert _join_lines(["the range -", "and more"], set()) == "the range - and more"


class TestPageNumbers:
    def test_number_must_count_up_with_the_pages(self):
        counting = [[("bottom", f"Report 7, page {n}")] for n in (4, 5, 6)]
        assert _detect_page_numbers(counting) == {(i, page[0]) for i, page in enumerate(counting)}
        years = [[("bottom", f"Revenue {year}")] for year in (2020, 2023, 2021)]
        assert _detect_page_numbers(years) == set()

    def test_page_of_total_is_recognised_in_a_short_document(self):
        pages = [[("bottom", "Page 1 of 2")], [("bottom", "Page 2 of 2")]]
        assert _detect_page_numbers(pages) == {(0, pages[0][0]), (1, pages[1][0])}
        assert _detect_page_numbers([[("bottom", "Step 1 of 5")], [("bottom", "3 of 9")]]) == set()


class TestRepeatingLines:
    def test_requires_multiple_pages(self):
        header = ("top", "CONFIDENTIAL")
        assert _detect_repeating_lines([[header, header], [header]]) == set()

    def test_top_and_bottom_are_counted_separately(self):
        header = ("top", "CONFIDENTIAL")
        footer = ("bottom", "CONFIDENTIAL")
        assert _detect_repeating_lines([[header, footer], [header], [header]]) == {header}


def test_failed_pdf_table_extraction_keeps_page_text(tmp_path: Path, monkeypatch):
    def fail(*_args, **_kwargs):
        raise ValueError("could not read table")

    source = tmp_path / "table.pdf"
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        page.draw_rect(pymupdf.Rect(60, 60, 200, 100))
        page.draw_rect(pymupdf.Rect(60, 100, 200, 140))
        page.insert_text((72, 80), "Keep this")
        pdf.save(source)
    monkeypatch.setattr("pdfplumber.table.Table.extract", fail)
    with pdfplumber.open(source) as pdf:
        assert pdf.pages[0].find_tables()
        page = _read_pdf_page(pdf.pages[0])

    assert not page.tables
    assert [word["text"] for word in page.words] == ["Keep", "this"]


class TestUniqueXrefs:
    def test_deduplicates(self):
        images = [(7, 0, 40, 40), (7, 0, 40, 40), (9, 0, 40, 40)]
        unique = _unique_image_xrefs(images)
        assert [item[0] for item in unique] == [7, 9]
