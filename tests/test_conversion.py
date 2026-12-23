"""Integration tests using small in-memory PDF and DOCX files."""

import json
import logging
import random
import struct
import zlib
from io import BytesIO
from pathlib import Path
from urllib.parse import unquote

import pymupdf
import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

from pdf_docx_to_markdown import ConversionConfig, convert_document_to_markdown


def _make_png(width: int = 40, height: int = 40) -> bytes:
    rng = random.Random(0)
    raw = b"".join(b"\x00" + rng.randbytes(3 * width) for _ in range(height))
    compressed = zlib.compress(raw)

    def chunk(ctype: bytes, data: bytes) -> bytes:
        c = ctype + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c) & 0xFFFFFFFF)

    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", compressed)
        + chunk(b"IEND", b"")
    )


def _make_simple_pdf(path: Path) -> None:
    """Create a minimal single-page PDF with text."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Hello PDF World", fontsize=12)
    page.insert_text((72, 120), "This is body text.", fontsize=10)
    doc.save(str(path))
    doc.close()


def _make_simple_docx(path: Path) -> None:
    """Create a minimal DOCX with a heading and paragraph."""
    doc = Document()
    doc.add_heading("Test Heading", level=1)
    doc.add_paragraph("This is a test paragraph.")
    doc.save(str(path))


def _make_image_only_pdf(path: Path) -> None:
    """Create a PDF with an image but no text (simulates scanned page)."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_image(pymupdf.Rect(50, 50, 200, 200), stream=_make_png(40, 40))
    doc.save(str(path))
    doc.close()


def _add_hyperlink(paragraph, text: str, url: str) -> None:
    rel_id = paragraph.part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rel_id)
    new_run = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


class TestPDFConversion:
    def test_converts_pdf_to_md(self, tmp_path: Path):
        pdf_path = tmp_path / "sample.pdf"
        _make_simple_pdf(pdf_path)

        result = convert_document_to_markdown(pdf_path, tmp_path)

        assert result is not None
        md_path = Path(result)
        assert md_path.exists()
        content = md_path.read_text(encoding="utf-8")
        assert "Hello PDF World" in content
        assert "body text" in content

    def test_pdf_produces_metadata(self, tmp_path: Path):
        pdf_path = tmp_path / "meta.pdf"
        _make_simple_pdf(pdf_path)

        result = convert_document_to_markdown(pdf_path, tmp_path)

        content = Path(result).read_text(encoding="utf-8")
        assert content.startswith("---")
        assert 'source: "meta.pdf"' in content
        assert "pages:" in content

    def test_missing_file_raises(self, tmp_path: Path):
        import pytest

        with pytest.raises(FileNotFoundError):
            convert_document_to_markdown(tmp_path / "nonexistent.pdf", tmp_path)

    def test_unsupported_extension_returns_none(self, tmp_path: Path):
        txt_path = tmp_path / "readme.txt"
        txt_path.write_text("hello")

        result = convert_document_to_markdown(txt_path, tmp_path)
        assert result is None

    def test_custom_config_thresholds(self, tmp_path: Path):
        pdf_path = tmp_path / "cfg.pdf"
        _make_simple_pdf(pdf_path)

        cfg = ConversionConfig(
            heading1_threshold=10,
            heading2_threshold=8,
            heading3_threshold=5,
        )
        result = convert_document_to_markdown(pdf_path, tmp_path, config=cfg)
        assert result is not None

    def test_scanned_pdf_warning(self, tmp_path: Path, caplog):
        pdf_path = tmp_path / "scanned.pdf"
        _make_image_only_pdf(pdf_path)

        with caplog.at_level(logging.WARNING):
            convert_document_to_markdown(pdf_path, tmp_path)

        assert any(
            "scanned" in r.message.lower() or "image" in r.message.lower()
            for r in caplog.records
            if r.levelno >= logging.WARNING
        )

    def test_duplicate_xref_writes_once(self, tmp_path: Path):
        pdf_path = tmp_path / "dup.pdf"
        doc = pymupdf.open()
        page = doc.new_page()
        png = _make_png(40, 40)
        xref = page.insert_image(pymupdf.Rect(50, 50, 150, 150), stream=png)
        page.insert_image(pymupdf.Rect(170, 50, 270, 150), xref=xref)
        page.insert_text((72, 220), "Caption", fontsize=12)
        doc.save(str(pdf_path))
        doc.close()

        convert_document_to_markdown(pdf_path, tmp_path)
        assert len(list((tmp_path / "dup_images").iterdir())) == 1

    def test_simple_image_that_compresses_well_is_kept(self, tmp_path: Path):
        image = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 100, 100), False)
        image.set_rect(image.irect, (200, 30, 30))
        source = tmp_path / "logo.pdf"
        with pymupdf.open() as pdf:
            page = pdf.new_page()
            page.insert_image(pymupdf.Rect(50, 50, 150, 150), stream=image.tobytes("png"))
            page.insert_image(pymupdf.Rect(50, 200, 60, 210), stream=_make_png(10, 10))
            pdf.save(source)

        convert_document_to_markdown(source, tmp_path)

        [extracted] = (tmp_path / "logo_images").iterdir()
        assert extracted.stat().st_size < 400
        assert pymupdf.Pixmap(str(extracted)).pixel(50, 50) == (200, 30, 30)

    @pytest.mark.parametrize("mask_size", [60, 30], ids=["same-size", "smaller-mask"])
    def test_transparent_image_keeps_its_transparency(self, tmp_path: Path, mask_size: int):
        image = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 60, 60), False)
        image.set_rect(pymupdf.IRect(0, 0, 60, 60), (0, 0, 0))
        image.set_rect(pymupdf.IRect(20, 20, 40, 40), (255, 0, 0))
        third = mask_size // 3
        mask = pymupdf.Pixmap(pymupdf.csGRAY, pymupdf.IRect(0, 0, mask_size, mask_size), False)
        mask.set_rect(mask.irect, (0,))
        mask.set_rect(pymupdf.IRect(third, third, 2 * third, 2 * third), (255,))
        source = tmp_path / "logo.pdf"
        with pymupdf.open() as pdf:
            page = pdf.new_page()
            page.insert_image(
                pymupdf.Rect(50, 50, 150, 150), stream=image.tobytes("png"), mask=mask.tobytes("png")
            )
            pdf.save(source)

        convert_document_to_markdown(source, tmp_path)

        [extracted] = (tmp_path / "logo_images").iterdir()
        result = pymupdf.Pixmap(str(extracted))
        assert result.alpha
        assert result.pixel(5, 5)[3] == 0
        assert result.pixel(30, 30) == (255, 0, 0, 255)

    def test_repeated_headers_are_removed_only_from_the_margin(self, tmp_path: Path):
        source = tmp_path / "report.pdf"
        with pymupdf.open() as pdf:
            for index in range(3):
                page = pdf.new_page()
                page.insert_text((72, 32), "Project status")
                page.insert_text((72, 155), "Project status")
                page.insert_text((72, 190), f"Unique text for page {index + 1}")
            pdf.save(source)

        result = convert_document_to_markdown(source, tmp_path)

        assert result is not None
        content = Path(result).read_text(encoding="utf-8")
        assert content.count("Project status") == 3
        assert content.count("Unique text for page") == 3


class TestDOCXConversion:
    def test_converts_docx_to_md(self, tmp_path: Path):
        docx_path = tmp_path / "sample.docx"
        _make_simple_docx(docx_path)

        result = convert_document_to_markdown(docx_path, tmp_path)

        assert result is not None
        md_path = Path(result)
        assert md_path.exists()
        content = md_path.read_text(encoding="utf-8")
        assert "Test Heading" in content
        assert "test paragraph" in content
        assert content.startswith("---")
        assert 'source: "sample.docx"' in content

    def test_paragraph_and_list_boundaries_render_as_separate_blocks(self, tmp_path: Path):
        source = tmp_path / "paragraphs.docx"
        doc = Document()
        doc.add_paragraph("First paragraph.")
        doc.add_paragraph("Second paragraph.")
        doc.add_paragraph("First item", style="List Number")
        doc.add_paragraph("Second item", style="List Number")
        doc.add_paragraph("Closing paragraph.")
        doc.save(source)

        result = convert_document_to_markdown(source, tmp_path)

        assert result is not None
        content = Path(result).read_text(encoding="utf-8")
        assert content.endswith(
            "First paragraph.\n\nSecond paragraph.\n\n"
            "1. First item\n2. Second item\n\nClosing paragraph."
        )

    def test_image_link_and_metadata_support_special_characters(self, tmp_path: Path):
        source = tmp_path / "[Notes] #1 (50%).docx"
        doc = Document()
        doc.part.relate_to("https://example.com/image.png", RELATIONSHIP_TYPE.IMAGE, is_external=True)
        image = _make_png()
        doc.add_picture(BytesIO(image))
        doc.save(source)

        result = convert_document_to_markdown(source, tmp_path)

        assert result is not None
        content = Path(result).read_text(encoding="utf-8")
        assert json.loads(content.splitlines()[1].removeprefix("source: ")) == source.name
        destination = "%5BNotes%5D%20%231%20%2850%25%29_images/img_1.png"
        assert f"![img_1.png]({destination})" in content
        assert (tmp_path / unquote(destination)).read_bytes() == image

    def test_docx_heading_becomes_markdown_heading(self, tmp_path: Path):
        docx_path = tmp_path / "headings.docx"
        _make_simple_docx(docx_path)

        result = convert_document_to_markdown(docx_path, tmp_path)

        content = Path(result).read_text(encoding="utf-8")
        assert "# Test Heading" in content

    def test_docx_heading_6(self, tmp_path: Path):
        docx_path = tmp_path / "h6.docx"
        doc = Document()
        doc.add_heading("Deep heading", level=6)
        doc.save(str(docx_path))

        content = Path(convert_document_to_markdown(docx_path, tmp_path)).read_text(encoding="utf-8")
        assert "###### Deep heading" in content

    def test_docx_numbered_list(self, tmp_path: Path):
        docx_path = tmp_path / "list.docx"
        doc = Document()
        doc.add_paragraph("Alpha", style="List Number")
        doc.add_paragraph("Beta", style="List Number")
        doc.save(str(docx_path))

        content = Path(convert_document_to_markdown(docx_path, tmp_path)).read_text(encoding="utf-8")
        assert "Alpha" in content
        assert "Beta" in content
        assert "1. Alpha" in content
        assert "2. Beta" in content

    def test_docx_hyperlink(self, tmp_path: Path):
        docx_path = tmp_path / "link.docx"
        doc = Document()
        para = doc.add_paragraph()
        _add_hyperlink(para, "Example", "https://example.com")
        doc.save(str(docx_path))

        content = Path(convert_document_to_markdown(docx_path, tmp_path)).read_text(encoding="utf-8")
        assert "[Example](https://example.com)" in content

    def test_docx_with_table(self, tmp_path: Path):
        docx_path = tmp_path / "table.docx"
        doc = Document()
        doc.add_paragraph("Before table")
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Name"
        table.cell(0, 1).text = "Value"
        table.cell(1, 0).text = "foo"
        table.cell(1, 1).text = "bar"
        doc.save(str(docx_path))

        result = convert_document_to_markdown(docx_path, tmp_path)

        content = Path(result).read_text(encoding="utf-8")
        assert "| Name | Value |" in content
        assert "| foo | bar |" in content

    def test_docx_merged_cells(self, tmp_path: Path):
        """Horizontally merged cells should not produce duplicate columns."""
        docx_path = tmp_path / "merged.docx"
        doc = Document()
        table = doc.add_table(rows=2, cols=3)
        table.cell(0, 0).text = "A"
        table.cell(0, 1).text = "B"
        table.cell(0, 2).text = "C"
        table.cell(1, 0).merge(table.cell(1, 1))
        table.cell(1, 0).text = "Merged"
        table.cell(1, 2).text = "Solo"
        doc.save(str(docx_path))

        result = convert_document_to_markdown(docx_path, tmp_path)

        content = Path(result).read_text(encoding="utf-8")
        assert "| A | B | C |" in content
        assert "Merged" in content
        assert "Solo" in content

    def test_docx_nested_table(self, tmp_path: Path):
        """Nested tables inside cells should be rendered inline."""
        from docx.oxml.ns import qn as _qn

        docx_path = tmp_path / "nested.docx"
        doc = Document()
        outer = doc.add_table(rows=1, cols=2)
        outer.cell(0, 0).text = "Left"
        inner_tbl = outer.cell(0, 1)._element.makeelement(_qn("w:tbl"), {})
        outer.cell(0, 1)._element.append(inner_tbl)
        tr = inner_tbl.makeelement(_qn("w:tr"), {})
        inner_tbl.append(tr)
        tc = tr.makeelement(_qn("w:tc"), {})
        tr.append(tc)
        p = tc.makeelement(_qn("w:p"), {})
        tc.append(p)
        r = p.makeelement(_qn("w:r"), {})
        p.append(r)
        t = r.makeelement(_qn("w:t"), {})
        t.text = "Nested"
        r.append(t)
        doc.save(str(docx_path))

        result = convert_document_to_markdown(docx_path, tmp_path)

        content = Path(result).read_text(encoding="utf-8")
        assert "Left" in content
        assert "Nested" in content


def _xml(fragment: str):
    namespace, _, rest = fragment.partition(">")
    return parse_xml(f"{namespace} {nsdecls('w')}>{rest}")


def _convert_body(doc, tmp_path: Path) -> str:
    source = tmp_path / "source.docx"
    doc.save(str(source))
    result = convert_document_to_markdown(source, tmp_path / "out")
    assert result is not None
    return Path(result).read_text(encoding="utf-8").split("---\n\n", 1)[-1]


class TestDOCXWrappedContent:
    @pytest.mark.parametrize(
        "wrapper",
        [
            '<w:ins w:id="1" w:author="a"><w:r><w:t>VALUE</w:t></w:r></w:ins>',
            '<w:moveTo w:id="1" w:author="a"><w:r><w:t>VALUE</w:t></w:r></w:moveTo>',
            "<w:sdt><w:sdtContent><w:r><w:t>VALUE</w:t></w:r></w:sdtContent></w:sdt>",
            '<w:fldSimple w:instr="DATE"><w:r><w:t>VALUE</w:t></w:r></w:fldSimple>',
            "<w:smartTag><w:r><w:t>VALUE</w:t></w:r></w:smartTag>",
        ],
        ids=["insertion", "move", "content-control", "field", "smart-tag"],
    )
    def test_wrapped_inline_text_is_kept(self, tmp_path: Path, wrapper: str):
        doc = Document()
        paragraph = doc.add_paragraph("before ")
        paragraph._p.append(_xml(wrapper))
        paragraph.add_run(" after")

        assert _convert_body(doc, tmp_path) == "before VALUE after"

    def test_deleted_and_moved_away_text_is_left_out(self, tmp_path: Path):
        doc = Document()
        paragraph = doc.add_paragraph("kept")
        paragraph._p.append(
            _xml('<w:del w:id="1" w:author="a"><w:r><w:delText>gone</w:delText></w:r></w:del>')
        )
        paragraph._p.append(
            _xml('<w:moveFrom w:id="2" w:author="a"><w:r><w:t>moved</w:t></w:r></w:moveFrom>')
        )

        assert _convert_body(doc, tmp_path) == "kept"

    def test_block_level_content_control_is_kept(self, tmp_path: Path):
        doc = Document()
        doc.add_paragraph("first")
        doc.element.body.sectPr.addprevious(
            _xml("<w:sdt><w:sdtContent><w:p><w:r><w:t>wrapped</w:t></w:r></w:p></w:sdtContent></w:sdt>")
        )

        assert _convert_body(doc, tmp_path) == "first\n\nwrapped"

    def test_table_cells_keep_images_links_and_wrapped_text(self, tmp_path: Path):
        image = _make_png()
        doc = Document()
        table = doc.add_table(rows=1, cols=3)
        table.cell(0, 0).paragraphs[0].add_run().add_picture(BytesIO(image))
        _add_hyperlink(table.cell(0, 1).paragraphs[0], "Example", "https://example.com")
        table.cell(0, 2).paragraphs[0]._p.append(
            _xml('<w:ins w:id="1" w:author="a"><w:r><w:t>inserted</w:t></w:r></w:ins>')
        )

        assert _convert_body(doc, tmp_path).startswith(
            "| ![img_1.png](source_images/img_1.png) | [Example](https://example.com) | inserted |"
        )

    def test_rows_and_cells_inside_content_controls_are_kept(self, tmp_path: Path):
        doc = Document()
        table = doc.add_table(rows=2, cols=2)
        for index, cell in enumerate(c for row in table.rows for c in row.cells):
            cell.text = f"c{index}"
        for element in (table.rows[1]._tr, table.rows[0].cells[1]._tc):
            wrapper = _xml("<w:sdt><w:sdtContent/></w:sdt>")
            element.addprevious(wrapper)
            wrapper[0].append(element)

        assert _convert_body(doc, tmp_path) == "| c0 | c1 |\n| --- | --- |\n| c2 | c3 |"

    def test_vertically_merged_cell_repeats_its_text(self, tmp_path: Path):
        doc = Document()
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).merge(table.cell(1, 0)).text = "tall"
        table.cell(0, 1).text = "a"
        table.cell(1, 1).text = "b"

        assert _convert_body(doc, tmp_path) == "| tall | a |\n| --- | --- |\n| tall | b |"


def _set_numbering(properties, num_id: int) -> None:
    properties.append(_xml(f'<w:numPr><w:numId w:val="{num_id}"/></w:numPr>'))


class TestDOCXNumberingTurnedOff:
    def test_paragraph_with_numbering_turned_off_is_plain_text(self, tmp_path: Path):
        doc = Document()
        doc.add_paragraph("item", style="List Bullet")
        paragraph = doc.add_paragraph("plain", style="List Bullet")
        _set_numbering(paragraph._p.get_or_add_pPr(), 0)
        paragraph = doc.add_paragraph("also plain")
        _set_numbering(paragraph._p.get_or_add_pPr(), 0)

        assert _convert_body(doc, tmp_path) == "- item\n\nplain\n\nalso plain"

    def test_style_can_turn_off_numbering_of_its_base_style(self, tmp_path: Path):
        doc = Document()
        style = doc.styles.add_style("Unnumbered", WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = doc.styles["List Number"]
        _set_numbering(style.element.get_or_add_pPr(), 0)
        doc.add_paragraph("numbered", style="List Number")
        doc.add_paragraph("plain", style="Unnumbered")

        assert _convert_body(doc, tmp_path) == "1. numbered\n\nplain"


def _add_notes(doc, kind: str, notes: dict[int, str]) -> Part:
    """Attach a footnotes or endnotes part holding the given note bodies."""
    body = "".join(f'<w:{kind} w:id="{key}">{xml}</w:{kind}>' for key, xml in notes.items())
    part = Part(
        PackURI(f"/word/{kind}s.xml"),
        f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}s+xml",
        f"<w:{kind}s {nsdecls('w', 'r')}>{body}</w:{kind}s>".encode(),
        doc.part.package,
    )
    doc.part.relate_to(part, getattr(RELATIONSHIP_TYPE, f"{kind.upper()}S"))
    return part


def _reference(paragraph, kind: str, note_id: int) -> None:
    paragraph._p.append(_xml(f'<w:r><w:{kind}Reference w:id="{note_id}"/></w:r>'))


class TestDOCXNotes:
    def test_footnotes_and_endnotes_follow_the_text_in_reference_order(self, tmp_path: Path):
        doc = Document()
        paragraph = doc.add_paragraph("One")
        _reference(paragraph, "footnote", 5)
        paragraph.add_run(" two")
        _reference(paragraph, "endnote", 1)
        cell = doc.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
        cell.add_run("cell")
        _reference(cell, "footnote", 2)
        _add_notes(doc, "footnote", {
            0: "<w:p><w:r><w:separator/></w:r></w:p>",
            2: "<w:p><w:r><w:t>From a table.</w:t></w:r></w:p>",
            5: "<w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> First.</w:t></w:r></w:p>"
               "<w:p><w:r><w:t>Second paragraph.</w:t></w:r></w:p>",
            9: "<w:p><w:r><w:t>Never referenced.</w:t></w:r></w:p>",
        })
        _add_notes(doc, "endnote", {1: "<w:p><w:r><w:t>At the end.</w:t></w:r></w:p>"})

        assert _convert_body(doc, tmp_path) == (
            "One[^1] two[^2]\n\n| cell[^3] |\n| --- |\n\n"
            "[^1]: First.\n\n    Second paragraph.\n\n"
            "[^2]: At the end.\n\n[^3]: From a table."
        )

    def test_footnote_links_use_their_own_relationships(self, tmp_path: Path):
        doc = Document()
        _reference(doc.add_paragraph("Text"), "footnote", 1)
        part = _add_notes(doc, "footnote", {
            1: '<w:p><w:hyperlink r:id="rId1"><w:r><w:t>source</w:t></w:r></w:hyperlink></w:p>',
        })
        assert part.relate_to("https://example.com/a", RELATIONSHIP_TYPE.HYPERLINK, is_external=True) == "rId1"

        assert "[^1]: [source](https://example.com/a)" in _convert_body(doc, tmp_path)


_TEXT_BOX = """
<w:r {ns} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
  xmlns:v="urn:schemas-microsoft-com:vml">
  <mc:AlternateContent>
    <mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:txbx>
      <w:txbxContent>{content}</w:txbxContent>
    </wps:txbx></wps:wsp></w:drawing></mc:Choice>
    <mc:Fallback><w:pict><v:shape><v:textbox>
      <w:txbxContent>{content}</w:txbxContent>
    </v:textbox></v:shape></w:pict></mc:Fallback>
  </mc:AlternateContent>
</w:r>"""


def _add_text_box(paragraph, *texts: str, properties: str = "") -> None:
    content = "".join(f"<w:p>{properties}<w:r><w:t>{text}</w:t></w:r></w:p>" for text in texts)
    paragraph._p.append(parse_xml(_TEXT_BOX.format(ns=nsdecls("w"), content=content)))


class TestDOCXTextBoxes:
    def test_text_box_follows_its_paragraph_once(self, tmp_path: Path):
        doc = Document()
        _add_text_box(doc.add_paragraph("Anchor"), "In the box", "Second line")
        _add_text_box(doc.add_paragraph(), "Alone")
        doc.add_paragraph("After")

        assert _convert_body(doc, tmp_path) == "Anchor\n\nIn the box\n\nSecond line\n\nAlone\n\nAfter"

    def test_text_box_in_a_table_cell_is_kept(self, tmp_path: Path):
        doc = Document()
        paragraph = doc.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
        paragraph.add_run("cell")
        _add_text_box(paragraph, "boxed")

        assert _convert_body(doc, tmp_path) == "| cell<br>boxed |\n| --- |"

    def test_list_continues_after_a_text_box(self, tmp_path: Path):
        doc = Document()
        _add_text_box(doc.add_paragraph("one", style="List Number"), "note")
        doc.add_paragraph("two", style="List Number")

        assert _convert_body(doc, tmp_path) == "1. one\n\nnote\n\n2. two"

    def test_list_inside_a_text_box_does_not_number_its_anchor(self, tmp_path: Path):
        doc = Document()
        numbering = '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'
        _add_text_box(doc.add_paragraph("Anchor"), "item", properties=numbering)

        assert _convert_body(doc, tmp_path).startswith("Anchor\n\n")

    def test_picture_in_a_text_box_appears_once(self, tmp_path: Path):
        doc = Document()
        picture = doc.add_paragraph()
        picture.add_run().add_picture(BytesIO(_make_png()))
        anchor = doc.add_paragraph("Anchor")
        _add_text_box(anchor, "caption")
        box = next(anchor._p.iter(qn("w:txbxContent")))
        box.append(picture._p)

        assert _convert_body(doc, tmp_path) == "Anchor\n\ncaption\n\n![img_1.png](source_images/img_1.png)"


class TestSkippedContent:
    def _skipped(self, source: Path, tmp_path: Path) -> list[str]:
        skipped: list[str] = []
        assert convert_document_to_markdown(source, tmp_path / "out", skipped=skipped)
        return skipped

    def test_docx_reports_images_and_objects_it_cannot_convert(self, tmp_path: Path):
        doc = Document()
        paragraph = doc.add_paragraph("Text")
        for _ in range(2):
            paragraph._p.append(OxmlElement("m:oMath", nsdecls={
                "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
            }))
        drawing = Part(PackURI("/word/media/image1.emf"), "image/x-emf", b"EMF", doc.part.package)
        doc.part.relate_to(drawing, RELATIONSHIP_TYPE.IMAGE)
        doc.part.relate_to("https://example.com/a.png", RELATIONSHIP_TYPE.IMAGE, is_external=True)
        source = tmp_path / "source.docx"
        doc.save(source)

        assert sorted(self._skipped(source, tmp_path)) == [
            "2 equations: not supported",
            "Image https://example.com/a.png: linked, not stored in the document",
            "Image image1.emf: unsupported type image/x-emf",
        ]

    def test_pdf_reports_scanned_and_empty_pages(self, tmp_path: Path):
        source = tmp_path / "source.pdf"
        with pymupdf.open() as pdf:
            for kind in ("scan", "scan", "text", "scan", "empty"):
                page = pdf.new_page()
                if kind == "scan":
                    page.insert_image(page.rect, stream=_make_png())
                elif kind == "text":
                    page.insert_text((72, 100), "Some text")
            pdf.save(source)

        assert self._skipped(source, tmp_path) == [
            "Pages 1-2, 4: scanned, no text to extract",
            "Page 5: empty, or drawn without text and images",
        ]


class TestDOCXEmphasis:
    def test_runs_with_the_same_style_share_their_markers(self, tmp_path: Path):
        doc = Document()
        paragraph = doc.add_paragraph("Some ")
        for text in ("bo", "ld", " "):
            paragraph.add_run(text).bold = True
        paragraph.add_run("and ")
        paragraph.add_run("italic").italic = True
        paragraph.add_run(", ")
        both = paragraph.add_run("both")
        both.bold = both.italic = True

        assert _convert_body(doc, tmp_path) == "Some **bold** and *italic*, ***both***"

    def test_space_between_bold_words_does_not_split_them(self, tmp_path: Path):
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("two").bold = True
        paragraph.add_run(" ")
        paragraph.add_run("words").bold = True

        assert _convert_body(doc, tmp_path) == "**two words**"

    def test_markers_stay_valid_next_to_punctuation_and_line_breaks(self, tmp_path: Path):
        doc = Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("Note:").bold = True
        paragraph.add_run("text")
        doc.add_paragraph().add_run("first\nsecond").bold = True
        doc.add_paragraph().add_run("Done.").bold = True

        assert _convert_body(doc, tmp_path) == "**Note**:text\n\n**first**\n**second**\n\n**Done.**"

    def test_styles_count_and_can_be_switched_off(self, tmp_path: Path):
        doc = Document()
        style = doc.styles.add_style("Remark", WD_STYLE_TYPE.PARAGRAPH)
        style.font.italic = True
        paragraph = doc.add_paragraph("remark ", style="Remark")
        paragraph.add_run("plain").italic = False
        doc.add_paragraph().add_run("strong", style="Strong")

        assert _convert_body(doc, tmp_path) == "*remark* plain\n\n**strong**"

    def test_heading_leaves_out_bold(self, tmp_path: Path):
        doc = Document()
        heading = doc.add_heading("", level=1)
        heading.add_run("About ").bold = True
        heading.add_run("Homo sapiens").italic = True

        assert _convert_body(doc, tmp_path) == "# About *Homo sapiens*"

    def test_links_tables_and_images(self, tmp_path: Path):
        doc = Document()
        paragraph = doc.add_paragraph()
        _add_hyperlink(paragraph, "site", "https://example.com")
        paragraph._p[-1][0].insert(0, _xml("<w:rPr><w:b/></w:rPr>"))
        run = paragraph.add_run()
        run.bold = True
        run.add_picture(BytesIO(_make_png()))
        doc.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0].add_run("Name").bold = True

        assert _convert_body(doc, tmp_path) == (
            "[**site**](https://example.com)![img_1.png](source_images/img_1.png)"
            "\n\n| **Name** |\n| --- |"
        )
