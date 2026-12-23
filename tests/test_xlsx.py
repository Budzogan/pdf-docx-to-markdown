"""Tests for Excel workbooks, including one saved by LibreOffice."""

import re
import tracemalloc
from datetime import date, datetime, time, timedelta
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image

from pdf_docx_to_markdown import ConversionConfig, convert_document_to_markdown
from pdf_docx_to_markdown.number_format import format_value

from .test_conversion import _make_png

DATA = Path(__file__).parent / "data"


def _convert(path: Path, output: Path) -> tuple[str, list[str]]:
    """Return the Markdown below the metadata, and what was reported as left out."""
    skipped: list[str] = []
    result = convert_document_to_markdown(path, output, ConversionConfig(show_progress=False), skipped)
    assert result is not None
    return Path(result).read_text(encoding="utf-8").split("---\n\n", 1)[1], skipped


def _convert_workbook(workbook: Workbook, folder: Path) -> tuple[str, list[str]]:
    path = folder / "book.xlsx"
    workbook.save(path)
    return _convert(path, folder)


def _edit(path: Path, part: str, old: str, new: str) -> None:
    """Change the XML of a saved workbook."""
    with ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    assert old.encode() in parts[part]
    parts[part] = parts[part].replace(old.encode(), new.encode())
    with ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


class TestNumberFormat:
    @pytest.mark.parametrize(
        ("value", "code", "expected"),
        [
            (1234.5, "General", "1234.5"),
            (0.1 + 0.2, "General", "0.3"),
            (123456789012, "General", "123456789012"),
            (0, "0.00", "0.00"),
            (2.675, "0.00", "2.68"),
            (-0.001, "0.00", "0.00"),
            (1234567.891, "#,##0.00", "1,234,567.89"),
            (0.256, "0.0%", "25.6%"),
            (-1234.5, "#,##0.00 [$€-1]", "-1,234.50 €"),
            (1234.5, '"$"#,##0.00', "$1,234.50"),
            (-1234.5, "#,##0.00_);(#,##0.00)", "(1,234.50)"),
            (-1234.5, '_-* #,##0.00\\ "€"_-;-* #,##0.00\\ "€"_-;_-* "-"??\\ "€"_-;_-@_-', "-1,234.50 €"),
            (0, '_-* #,##0.00\\ "€"_-;-* #,##0.00\\ "€"_-;_-* "-"??\\ "€"_-;_-@_-', "- €"),
            (5, '#,##0 "Kč"', "5 Kč"),
            (1234567, '#,##0.0,,"M"', "1.2M"),
            (7, "0000", "0007"),
            (123456789, "000-00-0000", "123-45-6789"),
            (1500, '[>=1000]#,##0.0,"k";0', "1.5k"),
            (12345, "0.00E+00", "1.23E+04"),
            (12345, "##0.0E+0", "12.3E+3"),
            (1.5, "# ?/?", "1 1/2"),
            (0.5, "# ?/8", "4/8"),
            (0, "0;-0;;@", ""),
            (12, ";;;", "12"),  # hidden in Excel, but it must not get lost
            ("abc", '"ID-"@', "ID-abc"),
            ("abc", "0.00", "abc"),
            (True, "General", "TRUE"),
        ],
    )
    def test_numbers_and_text(self, value, code: str, expected: str):
        assert format_value(value, code) == expected

    @pytest.mark.parametrize(
        ("value", "code", "expected"),
        [
            (datetime(2026, 3, 5), "dd.mm.yyyy", "05.03.2026"),
            (datetime(2026, 3, 5), "d. mmmm yyyy", "5. March 2026"),
            (datetime(2026, 3, 5), "[$-F800]dddd, mmmm dd, yyyy", "Thursday, March 05, 2026"),
            (datetime(2026, 3, 5), "mm-dd-yy", "2026-03-05"),  # depends on the computer in Excel
            (datetime(2026, 3, 5, 14, 5), "m/d/yy h:mm", "2026-03-05 14:05"),
            (datetime(2026, 3, 5, 14, 5), "h:mm AM/PM", "2:05 PM"),
            (datetime(2026, 3, 5, 14, 5), "mm/yyyy hh:mm", "03/2026 14:05"),
            (datetime(2026, 3, 5), "General", "2026-03-05"),
            (date(2026, 3, 5), "yyyy-mm-dd", "2026-03-05"),
            (time(9, 5, 7), "h:mm:ss", "9:05:07"),
            (time(0, 1, 2, 300000), "mm:ss.0", "01:02.3"),
            (timedelta(hours=30, minutes=5), "[h]:mm", "30:05"),
        ],
    )
    def test_dates_and_times(self, value, code: str, expected: str):
        assert format_value(value, code) == expected


class TestTables:
    def test_each_sheet_gets_a_heading_and_a_table(self, tmp_path: Path):
        workbook = Workbook()
        workbook.active.title = "First"
        workbook.active.append(["a|b", "two\nlines"])
        workbook.active.append([1, None])
        workbook.create_sheet("Second").append(["x", "y"])

        text, skipped = _convert_workbook(workbook, tmp_path)

        assert text == (
            "## First\n\n| a\\|b | two<br>lines |\n| --- | --- |\n| 1 |  |\n\n"
            "## Second\n\n| x | y |\n| --- | --- |"
        )
        assert skipped == []

    def test_empty_rows_divide_tables_and_the_edges_are_dropped(self, tmp_path: Path):
        workbook = Workbook()
        sheet = workbook.active
        sheet["C3"] = "Title"
        for cell, value in {"C5": "a", "D5": "b", "C6": 1, "D6": 2, "F9": "c", "J9": "d"}.items():
            sheet[cell] = value

        text, _ = _convert_workbook(workbook, tmp_path)

        assert text == (
            "## Sheet\n\nTitle\n\n| a | b |\n| --- | --- |\n| 1 | 2 |\n\n| c |  | d |\n| --- | --- | --- |"
        )

    def test_merged_cells(self, tmp_path: Path):
        workbook = Workbook()
        sheet = workbook.active
        sheet["A1"] = "Wide title"
        sheet.merge_cells("A1:C2")
        for row, values in enumerate([["North", 1, 2], [None, 3, 4], [None] * 3, [None, 5, 6]], start=3):
            for column, value in enumerate(values, start=1):
                sheet.cell(row, column, value)
        sheet.merge_cells("A3:A6")

        text, _ = _convert_workbook(workbook, tmp_path)

        # The text of a tall cell is repeated, as in DOCX tables, and its empty row does not divide the table.
        assert text == (
            "## Sheet\n\n| Wide title |  |  |\n| --- | --- | --- |\n"
            "| North | 1 | 2 |\n| North | 3 | 4 |\n| North | 5 | 6 |"
        )

    def test_hidden_content_is_left_out_and_reported(self, tmp_path: Path):
        workbook = Workbook()
        sheet = workbook.active
        for row in (["a", "secret", "b", "c", "d"], ["filtered", 0, 0, 0, 0], [1, 2, 3, 4, 5]):
            sheet.append(row)
        sheet.row_dimensions[2].hidden = True
        for column in "BDE":
            sheet.column_dimensions[column].hidden = True
        workbook.create_sheet("Private").sheet_state = "hidden"
        workbook.create_sheet("Deep").sheet_state = "veryHidden"
        workbook.create_sheet("Nothing")

        text, skipped = _convert_workbook(workbook, tmp_path)

        assert text == "## Sheet\n\n| a | b |\n| --- | --- |\n| 1 | 3 |\n\n## Nothing"
        assert skipped == [
            'Sheet "Sheet": 1 hidden row',
            'Sheet "Sheet": hidden columns B, D-E',
            'Sheet "Private": hidden',
            'Sheet "Deep": hidden',
            'Sheet "Nothing": empty',
        ]

    def test_control_characters_of_excel_are_decoded(self, tmp_path: Path):
        workbook = Workbook()
        workbook.active.append(["one_x000D_\ntwo", "b"])
        text, _ = _convert_workbook(workbook, tmp_path)
        assert "| one<br>two | b |" in text


class TestFormulas:
    def test_formulas_without_saved_values_are_shown_and_reported(self, tmp_path: Path):
        workbook = Workbook()
        workbook.active.append([2, "=A1*2"])
        text, skipped = _convert_workbook(workbook, tmp_path)
        assert "| 2 | `=A1*2` |" in text
        assert len(skipped) == 1
        assert skipped[0].startswith('Sheet "Sheet": 1 formula without a saved value (B1)')

    def test_empty_result_is_not_a_missing_value(self, tmp_path: Path):
        workbook = Workbook()
        workbook.active.append(["a", '=""', "b"])
        path = tmp_path / "book.xlsx"
        workbook.save(path)
        with ZipFile(path) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
        cell = re.search(r'<c r="B1".*?</c>', sheet)
        assert cell
        _edit(path, "xl/worksheets/sheet1.xml", cell[0], '<c r="B1" t="str"><f>""</f><v></v></c>')

        text, skipped = _convert(path, tmp_path)

        assert "| a |  | b |" in text
        assert skipped == []


class TestLinksAndDrawings:
    def test_hyperlinks(self, tmp_path: Path):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Docs [1]", "Inside", "Area", "Area"])
        sheet["A1"].hyperlink = "https://example.com/a (b)?x=1|2"
        sheet["B1"].hyperlink = "#Sheet!A1"
        sheet["B1"].hyperlink.location = "Sheet!A1"
        sheet["B1"].hyperlink.target = None
        sheet["C1"].hyperlink = "https://example.com/area"
        sheet["C1"].hyperlink.ref = "C1:D1"

        text, _ = _convert_workbook(workbook, tmp_path)

        area = "[Area](https://example.com/area)"
        assert f"| [Docs \\[1\\]](https://example.com/a%20%28b%29?x=1%7C2) | Inside | {area} | {area} |" in text

    def test_images_are_placed_between_tables_and_saved_once(self, tmp_path: Path):
        workbook = Workbook()
        sheet = workbook.active
        for row, value in ((1, "above"), (20, "below")):
            sheet.cell(row, 1, value)
        png = _make_png()
        sheet.add_image(Image(BytesIO(png)), "A3")

        text, skipped = _convert_workbook(workbook, tmp_path)

        assert text == "## Sheet\n\nabove\n\n![img_1.png](book_images/img_1.png)\n\nbelow"
        assert (tmp_path / "book_images" / "img_1.png").read_bytes()[:8] == png[:8]
        assert skipped == []

    def test_unsupported_image_type_is_reported(self, tmp_path: Path):
        workbook = Workbook()
        workbook.active.add_image(Image(BytesIO(_make_png())), "A1")
        path = tmp_path / "book.xlsx"
        workbook.save(path)
        with ZipFile(path) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        with ZipFile(path, "w") as archive:
            for name, content in parts.items():
                content = content if name.endswith(".png") else content.replace(b"image1.png", b"image1.emf")
                archive.writestr(name.replace("image1.png", "image1.emf"), content)

        text, skipped = _convert(path, tmp_path)

        assert "![" not in text
        assert 'Sheet "Sheet": image image1.emf, unsupported type image/emf' in skipped
        assert not (tmp_path / "book_images").exists()

    def test_charts_and_comments_are_reported(self, tmp_path: Path):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["a", "b"])
        sheet.append([1, 2])
        sheet["A1"].comment = Comment("Check this", "Someone")
        for anchor in ("D1", "D20"):
            chart = BarChart()
            chart.add_data(Reference(sheet, min_col=1, min_row=1, max_row=2), titles_from_data=True)
            sheet.add_chart(chart, anchor)
        workbook.create_chartsheet("Diagram").add_chart(BarChart())

        _, skipped = _convert_workbook(workbook, tmp_path)

        assert sorted(skipped) == [
            'Sheet "Diagram": a chartsheet, not supported',
            'Sheet "Sheet": 1 cell comment, not supported',
            'Sheet "Sheet": 2 charts, not supported',
        ]


class TestWholeFiles:
    def test_workbook_saved_by_libreoffice(self, tmp_path: Path):
        text, skipped = _convert(DATA / "libreoffice.xlsx", tmp_path)

        assert text == """## Sales | 2026

Quarterly report

| Region | Date | Share | Amount |
| --- | --- | --- | --- |
| North | 05.03.2026 | 25.6% | 1,234.50 € |
| North | 05.04.2026 | 50.0% | -20.00 € |
| Total \\| all |  |  | 1,214.50 € |

![img_1.png](libreoffice_images/img_1.png)

| Site | Note |
| --- | --- |
| [Docs](https://example.com/a%20%28b%29?x=1%7C2) | two<br>lines |
| [Formula link](https://example.org) | TRUE |
| [mail](mailto:a@example.com) | #DIV/0! |

| x | y |
| --- | --- |
| z |  |

## Empty"""
        assert sorted(skipped) == [
            'Sheet "Empty": empty',
            'Sheet "Hidden": hidden',
            'Sheet "Sales | 2026": 1 cell comment, not supported',
            'Sheet "Sales | 2026": 1 chart, not supported',
            'Sheet "Sales | 2026": 1 hidden row',
            'Sheet "Sales | 2026": hidden column H',
        ]

    def test_damaged_workbook_fails(self, tmp_path: Path):
        path = tmp_path / "broken.xlsx"
        path.write_bytes(b"not a workbook")
        assert convert_document_to_markdown(path, tmp_path) is None

    def test_strict_workbook_fails_with_a_reason(self, tmp_path: Path, caplog: pytest.LogCaptureFixture):
        path = tmp_path / "strict.xlsx"
        Workbook().save(path)
        _edit(
            path,
            "xl/workbook.xml",
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            "http://purl.oclc.org/ooxml/spreadsheetml/main",
        )
        assert convert_document_to_markdown(path, tmp_path) is None
        assert "Strict Open XML" in caplog.text

    def test_values_in_the_far_corners_of_a_sheet(self, tmp_path: Path):
        workbook = Workbook()
        for cell, value in {"A1": "a", "XFD1": "b", "A1048576": "c", "XFD1048576": "d"}.items():
            workbook.active[cell] = value
        workbook.active["B2"] = "merged"
        workbook.active.merged_cells.add("B2:XFC1048570")

        text, _ = _convert_workbook(workbook, tmp_path)

        assert text.count("\n") < 10
        assert len(text) < 200

    def test_large_sheet_needs_little_memory(self, tmp_path: Path):
        workbook = Workbook(write_only=True)
        sheet = workbook.create_sheet("Large")
        for number in range(5_000):
            sheet.append([number, "text", number / 7, None, "more"])
        path = tmp_path / "large.xlsx"
        workbook.save(path)

        tracemalloc.start()
        text, _ = _convert(path, tmp_path)
        peak = tracemalloc.get_traced_memory()[1]
        tracemalloc.stop()

        assert text.count("\n") == 5_002
        # Reading row by row takes about 1.6 MB here; loading all cells at once takes 8 MB.
        assert peak < 4_000_000
