"""Tests for PowerPoint presentations, including one saved by LibreOffice."""

from io import BytesIO
from pathlib import Path
from typing import Any

import pytest
from pptx import Presentation
from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.util import Inches

from pdf_docx_to_markdown import ConversionConfig, convert_document_to_markdown

from .test_conversion import _make_png

DATA = Path(__file__).parent / "data"
NAMESPACES = (
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
    'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"'
)
TITLE, TITLE_AND_BODY, TITLE_ONLY, BLANK = 0, 1, 5, 6


def _convert(path: Path, output: Path) -> tuple[str, list[str]]:
    """Return the Markdown below the metadata, and what was reported as left out."""
    skipped: list[str] = []
    result = convert_document_to_markdown(path, output, ConversionConfig(show_progress=False), skipped)
    assert result is not None
    return Path(result).read_text(encoding="utf-8").split("---\n\n", 1)[1], skipped


def _convert_deck(deck: Any, folder: Path) -> tuple[str, list[str]]:
    path = folder / "deck.pptx"
    deck.save(path)
    return _convert(path, folder)


def _slide(deck: Any, layout: int = BLANK, title: str = "") -> Any:
    slide = deck.slides.add_slide(deck.slide_layouts[layout])
    if title:
        slide.shapes.title.text = title
    return slide


def _box(parent: Any, left: float, top: float, text: str, height: float = 0.5) -> Any:
    box = parent.shapes.add_textbox(Inches(left), Inches(top), Inches(2), Inches(height))
    box.text_frame.text = text
    return box


def _paragraphs(frame: Any, *paragraphs: tuple[int, str, str]) -> None:
    """Fill a text frame with paragraphs of a level, a bullet element and a text."""
    body = frame._txBody
    for paragraph in list(frame.paragraphs):
        body.remove(paragraph._p)
    for level, bullet, text in paragraphs:
        body.append(parse_xml(
            f'<a:p {NAMESPACES}><a:pPr lvl="{level}">{bullet}</a:pPr><a:r><a:t>{text}</a:t></a:r></a:p>'
        ))


class TestText:
    def test_titles_bullets_and_notes(self, tmp_path: Path):
        deck = Presentation()
        slide = _slide(deck, TITLE, "Yearly\nreview")
        slide.placeholders[1].text = "Not a bullet"  # the layout switches the bullets off
        slide = _slide(deck, TITLE_AND_BODY, "Agenda")
        frame = slide.placeholders[1].text_frame
        frame.text = "First"
        for level, text in ((1, "Detail"), (2, "Deeper"), (0, "Second")):
            paragraph = frame.add_paragraph()
            paragraph.level, paragraph.text = level, text
        slide.notes_slide.notes_text_frame.text = "Smile"

        text, skipped = _convert_deck(deck, tmp_path)

        assert text == (
            "<!-- Slide 1 -->\n\n## Yearly review\n\nNot a bullet\n\n"
            "<!-- Slide 2 -->\n\n## Agenda\n\n"
            "- First\n  - Detail\n    - Deeper\n- Second\n\n### Notes\n\nSmile"
        )
        assert skipped == []

    def test_numbered_lists(self, tmp_path: Path):
        deck = Presentation()
        frame = _box(_slide(deck), 1, 1, "").text_frame
        number = '<a:buAutoNum type="arabicPeriod"/>'
        bullet, none = '<a:buChar char="•"/>', "<a:buNone/>"
        _paragraphs(
            frame,
            (0, number, "one"), (1, bullet, "inside"), (1, number, "a"), (1, number, "b"), (0, number, "two"),
            (0, none, "Plain"),
            (0, '<a:buAutoNum type="arabicPeriod" startAt="4"/>', "four"),
        )

        text, _ = _convert_deck(deck, tmp_path)

        assert "1. one\n   - inside\n   1. a\n   2. b\n2. two\n\nPlain\n\n4. four" in text

    def test_bold_italic_links_and_line_breaks(self, tmp_path: Path):
        deck = Presentation()
        slide = _slide(deck)
        paragraph = _box(slide, 1, 1, "").text_frame.paragraphs[0]
        for text, bold, italic, url in (
            ("A ", False, False, ""), ("strong", True, False, ""), (" and ", False, False, ""),
            ("slanted", False, True, ""), (" see ", False, False, ""),
            ("our ", False, False, "https://example.com/a (b)"),
            ("site", True, False, "https://example.com/a (b)"),
        ):
            run = paragraph.add_run()
            run.text, run.font.bold, run.font.italic = text, bold, italic
            if url:
                run.hyperlink.address = url
        paragraph.add_line_break()
        paragraph.add_run().text = "next line"
        button = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(3), Inches(2), Inches(1))
        button.text_frame.text = "Button"
        button.click_action.hyperlink.address = "https://example.org"
        jump = _box(slide, 1, 5, "Go to first slide")
        jump.click_action.target_slide = slide

        text, _ = _convert_deck(deck, tmp_path)

        assert "A **strong** and *slanted* see [our **site**](https://example.com/a%20%28b%29)\nnext line" in text
        assert "[Button](https://example.org)" in text
        assert text.endswith("Go to first slide")

    def test_repeated_footers_are_left_out(self, tmp_path: Path):
        deck = Presentation()
        slide = _slide(deck, TITLE_ONLY, "Title")
        for kind, text in (("ftr", "Company"), ("sldNum", "1")):
            box = _box(slide, 1, 6, text)
            box._element.nvSpPr.nvPr.append(parse_xml(f'<p:ph {NAMESPACES} type="{kind}" idx="11"/>'))
        text, _ = _convert_deck(deck, tmp_path)
        assert text == "<!-- Slide 1 -->\n\n## Title"


class TestOrder:
    def test_top_to_bottom_and_left_to_right(self, tmp_path: Path):
        deck = Presentation()
        slide = _slide(deck, TITLE_AND_BODY, "Title")
        _box(slide, 1, 6.9, "bottom")
        _box(slide, 5, 0.3, "above right")
        _box(slide, 1, 0.4, "above left")  # a little lower, but in the same row
        slide.placeholders[1].text = "body"  # its place comes from the layout

        text, _ = _convert_deck(deck, tmp_path)

        assert text.split("\n\n")[1:] == ["## Title", "above left", "above right", "- body", "bottom"]

    def test_groups_stay_together(self, tmp_path: Path):
        deck = Presentation()
        slide = _slide(deck)
        group = slide.shapes.add_group_shape()
        _box(group, 5, 1, "group 2")
        _box(group, 1, 1, "group 1")
        inner = group.shapes.add_group_shape()
        _box(inner, 1, 3, "group 3")
        _box(slide, 1, 5, "after")

        text, _ = _convert_deck(deck, tmp_path)

        assert text.split("\n\n")[1:] == ["group 1", "group 2", "group 3", "after"]


class TestTablesAndCharts:
    def test_table_with_merged_cells(self, tmp_path: Path):
        deck = Presentation()
        table = _slide(deck).shapes.add_table(3, 3, Inches(1), Inches(1), Inches(6), Inches(1)).table
        for row, values in enumerate((("Region", "Both", ""), ("North", "1|2", "3"), ("", "4\n5", "6"))):
            for column, value in enumerate(values):
                table.cell(row, column).text = value
        table.cell(0, 1).merge(table.cell(0, 2))
        table.cell(1, 0).merge(table.cell(2, 0))

        text, _ = _convert_deck(deck, tmp_path)

        assert text.endswith(
            "| Region | Both |  |\n| --- | --- | --- |\n| North | 1\\|2 | 3 |\n| North | 4<br>5 | 6 |"
        )

    def test_chart_data(self, tmp_path: Path):
        deck = Presentation()
        slide = _slide(deck)
        data: Any = CategoryChartData(number_format="0%")
        data.categories = ["East", "West"]
        data.add_series("2025", (0.1, 0.25))
        data.add_series("2026", (0.3, None))
        place = Inches(1), Inches(1), Inches(4), Inches(2)
        chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *place, data).chart
        chart.has_title = True
        chart.chart_title.text_frame.text = "Share"

        text, skipped = _convert_deck(deck, tmp_path)

        assert text.endswith(
            "**Share**\n\n|  | 2025 | 2026 |\n| --- | --- | --- |\n| East | 10% | 30% |\n| West | 25% |  |"
        )
        assert skipped == []

    def test_scatter_bubble_and_nested_categories(self, tmp_path: Path):
        deck = Presentation()
        place = Inches(1), Inches(1), Inches(4), Inches(2)
        data: Any = XyChartData()
        points = data.add_series("Points")
        points.add_data_point(1, 2)
        points.add_data_point(1.5, 4)
        _slide(deck).shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, *place, data)
        data = BubbleChartData()
        data.add_series("Size").add_data_point(1, 2, 30)
        _slide(deck).shapes.add_chart(XL_CHART_TYPE.BUBBLE, *place, data)
        data = CategoryChartData()
        year = data.add_category("2026")
        year.add_sub_category("May")
        year.add_sub_category("June")
        data.add_series("Sales", (1, 2))
        _slide(deck).shapes.add_chart(XL_CHART_TYPE.LINE, *place, data)

        text, _ = _convert_deck(deck, tmp_path)

        assert "| X | Points |\n| --- | --- |\n| 1 | 2 |\n| 1.5 | 4 |" in text
        assert "| X | Size | Size (size) |\n| --- | --- | --- |\n| 1 | 2 | 30 |" in text
        assert "| 2026 / May | 1 |\n| 2026 / June | 2 |" in text

    def test_chart_without_data_is_reported(self, tmp_path: Path):
        deck = Presentation()
        data: Any = CategoryChartData()
        data.categories = ["a"]
        _slide(deck).shapes.add_chart(XL_CHART_TYPE.LINE, 0, 0, Inches(2), Inches(2), data)
        assert _convert_deck(deck, tmp_path)[1] == ["Slide 1: 1 empty chart, not supported"]


class TestImagesAndReport:
    def test_images_are_saved_once_with_their_description(self, tmp_path: Path):
        deck = Presentation()
        for number in (1, 2):
            picture = _slide(deck).shapes.add_picture(BytesIO(_make_png()), Inches(1), Inches(1))
            picture._element.nvPicPr.cNvPr.set("descr", f"Photo [{number}]\nof us")
        picture.click_action.hyperlink.address = "https://example.com"

        text, _ = _convert_deck(deck, tmp_path)

        assert "![Photo (1) of us](deck_images/img_1.png)" in text
        assert "[![Photo (2) of us](deck_images/img_1.png)](https://example.com)" in text
        assert [path.name for path in (tmp_path / "deck_images").iterdir()] == ["img_1.png"]

    def test_unsupported_image_type_is_reported(self, tmp_path: Path):
        deck = Presentation()
        slide = _slide(deck)
        picture = slide.shapes.add_picture(BytesIO(_make_png()), 0, 0)
        part = slide.part.related_part(picture._element.blip_rId)
        part._content_type = "image/x-emf"
        part.partname = PackURI("/ppt/media/drawing.emf")
        text, skipped = _convert_deck(deck, tmp_path)
        assert "![" not in text
        assert skipped == ["Slide 1: image drawing.emf, unsupported type image/x-emf"]

    def test_video_audio_and_hidden_slides(self, tmp_path: Path):
        deck = Presentation()
        for kind in ("video", "audio"):
            movie = _slide(deck).shapes.add_movie(
                BytesIO(b"media"), 0, 0, Inches(2), Inches(2), BytesIO(_make_png()), "video/mp4"
            )
            media = movie._element.nvPicPr.nvPr[0]
            media.tag = media.tag.replace("video", kind)
        _slide(deck, TITLE_ONLY, "Secret")._element.set("show", "0")
        _slide(deck)

        text, skipped = _convert_deck(deck, tmp_path)

        assert text.count("![") == 1  # the still image of the video, not the loudspeaker
        assert "Secret" not in text
        assert skipped == [
            "Slide 1: 1 video, not supported",
            "Slide 2: 1 audio clip, not supported",
            "Slide 3: hidden",
            "Slide 4: empty, or drawn without text and images",
        ]

    @pytest.mark.parametrize(
        ("uri", "content", "name"),
        [
            (
                "http://schemas.openxmlformats.org/drawingml/2006/diagram",
                '<d:relIds xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/diagram"/>',
                "SmartArt diagram",
            ),
            ("http://schemas.openxmlformats.org/presentationml/2006/ole", "<p:oleObj/>", "embedded object"),
            ("http://schemas.microsoft.com/office/drawing/2014/chartex", "", "new-style chart"),
        ],
    )
    def test_unsupported_frames_are_reported(self, tmp_path: Path, uri: str, content: str, name: str):
        deck = Presentation()
        # Newer content comes with a replacement for older programs, which must not be read as well.
        _slide(deck).shapes._spTree.append(parse_xml(
            f'<mc:AlternateContent {NAMESPACES}><mc:Choice Requires="x"><p:graphicFrame>'
            '<p:nvGraphicFramePr><p:cNvPr id="9" name="x"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            f'<a:graphic><a:graphicData uri="{uri}">{content}</a:graphicData></a:graphic>'
            "</p:graphicFrame></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id=\"8\" name=\"y\"/>"
            "<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Replacement</a:t>"
            "</a:r></a:p></p:txBody></p:sp></mc:Fallback></mc:AlternateContent>"
        ))
        text, skipped = _convert_deck(deck, tmp_path)
        assert text == "<!-- Slide 1 -->"
        assert skipped == [f"Slide 1: 1 {name}, not supported"]

    def test_equations_hidden_objects_and_comments_are_reported(self, tmp_path: Path):
        deck = Presentation()
        slide = _slide(deck)
        paragraph = _box(slide, 1, 1, "Area").text_frame.paragraphs[0]._p
        paragraph.append(parse_xml(f"<a14:m {NAMESPACES}><m:oMath/></a14:m>"))
        _box(slide, 1, 3, "invisible")._element.nvSpPr.cNvPr.set("hidden", "1")
        comments = f'<p:cmLst {NAMESPACES}><p:cm><p:text>one</p:text></p:cm><p:cm/></p:cmLst>'
        part = Part(
            PackURI("/ppt/comments/comment1.xml"),
            "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
            slide.part.package,
            comments.encode(),
        )
        slide.part.relate_to(part, RELATIONSHIP_TYPE.COMMENTS)

        text, skipped = _convert_deck(deck, tmp_path)

        assert text.endswith("Area")
        assert skipped == [
            "Slide 1: 1 equation, not supported",
            "Slide 1: 1 hidden object, not supported",
            "Slide 1: 2 comments, not supported",
        ]


class TestWholeFiles:
    def test_presentation_saved_by_libreoffice(self, tmp_path: Path):
        text, skipped = _convert(DATA / "libreoffice.pptx", tmp_path)

        assert text == """<!-- Slide 1 -->

## Yearly review

Prepared by the team

<!-- Slide 2 -->

## Agenda

- First point
  - Detail with **bold** and *italic*
- [Website](https://example.com/a_%28b%29)

### Notes

Remember to smile

Second note

<!-- Slide 3 -->

## Boxes

left

right

group first

group second

bottom

![A test pattern](libreoffice_images/img_1.png)

<!-- Slide 4 -->

## Data

| Region | Q1 | Q2 |
| --- | --- | --- |
| North | 1\\|2 | 3 |
| North | 4 | 5 |

**Share**

|  | 2025 | 2026 |
| --- | --- | --- |
| East | 10% | 30% |
| West | 25% |  |

| X | Points |
| --- | --- |
| 1 | 2 |
| 1.5 | 4 |

<!-- Slide 6 -->

## Film

![img_2.png](libreoffice_images/img_2.png)

<!-- Slide 7 -->"""
        assert skipped == [
            "Slide 5: hidden",
            "Slide 6: 1 video, not supported",
            "Slide 7: empty, or drawn without text and images",
        ]

    def test_damaged_presentation_fails(self, tmp_path: Path):
        path = tmp_path / "broken.pptx"
        path.write_bytes(b"not a presentation")
        assert convert_document_to_markdown(path, tmp_path) is None
