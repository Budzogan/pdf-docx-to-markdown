"""Convert Word documents with python-docx."""

from __future__ import annotations

import logging
import re
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from tqdm import tqdm

from .shared import (
    ConversionConfig,
    _escape_markdown_cell,
    _markdown_image,
    _yaml_frontmatter,
)

logger = logging.getLogger(__name__)

_CONTENT_TYPE_EXT = {
    "image/png": "png",
    "image/jpeg": "jpg",
    "image/jpg": "jpg",
    "image/gif": "gif",
    "image/bmp": "bmp",
    "image/tiff": "tiff",
    "image/tif": "tif",
    "image/webp": "webp",
    "image/svg+xml": "svg",
}

# Word wraps live content in these; "w:del" and "w:moveFrom" are deliberately absent.
_DOCX_WRAPPER_TAGS = frozenset(
    qn(f"w:{name}")
    for name in ("ins", "moveTo", "sdt", "sdtContent", "smartTag", "fldSimple", "customXml")
)

_DOCX_HEADING_PREFIXES = {
    "Title": "# ",
    "Subtitle": "## ",
    "Heading 1": "# ",
    "Heading 2": "## ",
    "Heading 3": "### ",
    "Heading 4": "#### ",
    "Heading 5": "##### ",
    "Heading 6": "###### ",
}

_DOCX_NOTE_PARTS = {
    "footnote": RELATIONSHIP_TYPE.FOOTNOTES,
    "endnote": RELATIONSHIP_TYPE.ENDNOTES,
}

_TEXT_BOX_CONTENT = qn("w:txbxContent")

_BLIP = qn("a:blip")

_MC_ALTERNATE_CONTENT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
_DOCX_UNSUPPORTED = {
    "equation": "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath",
    "chart": "{http://schemas.openxmlformats.org/drawingml/2006/chart}chart",
    "SmartArt diagram": "{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds",
}

_SKIP_CONTENT_TYPES = {
    "image/x-emf",
    "image/x-wmf",
    "image/emf",
    "image/wmf",
    "application/x-msmetafile",
}


def _image_extension(content_type: str) -> str | None:
    """Map a DOCX image content type to a file extension, or None to skip."""
    ct = (content_type or "").lower().strip()
    if ct in _SKIP_CONTENT_TYPES:
        return None
    if ct in _CONTENT_TYPE_EXT:
        return _CONTENT_TYPE_EXT[ct]
    subtype = ct.split("/")[-1]
    if subtype in {"x-emf", "x-wmf", "emf", "wmf"}:
        return None
    if subtype in {"png", "jpeg", "jpg", "gif", "bmp", "tiff", "tif", "webp"}:
        return "jpg" if subtype == "jpeg" else subtype
    return None


@dataclass
class _DocxContext:
    """What rendering needs besides the element itself. Notes live in their own document part."""

    doc: Any
    part: Any
    stem: str
    images: dict[str, str]  # relationship id in this part -> image filename
    notes: _DocxNotes


class _DocxNotes:
    """Footnotes and endnotes, numbered in the order in which the text refers to them."""

    def __init__(self) -> None:
        self.contexts: dict[str, _DocxContext] = {}
        self.elements: dict[tuple[str, str], Any] = {}
        self.order: list[tuple[str, str]] = []

    def reference(self, kind: str, note_id: str) -> str:
        key = (kind, note_id)
        if key not in self.elements:
            return ""
        if key not in self.order:
            self.order.append(key)
        return f"[^{self.order.index(key) + 1}]"

    def definitions(self) -> list[str]:
        blocks: list[str] = []
        # A note can refer to a further note, so the list may grow while it is read.
        for number, key in enumerate(self.order, start=1):
            content = _docx_blocks(self.elements[key], self.contexts[key[0]])
            text = "\n\n".join(content).replace("\n", "\n    ").replace("\n    \n", "\n\n")
            blocks.append(f"[^{number}]: {text}")
        return blocks


def _save_docx_images(
    part: Any, images_dir: Path, skipped: list[str], first_number: int = 1
) -> dict[str, str]:
    """Write the images a document part refers to, and map relationship ids to filenames."""
    image_map: dict[str, str] = {}
    for rel in part.rels.values():
        if rel.reltype != RELATIONSHIP_TYPE.IMAGE:
            continue
        if rel.is_external:
            skipped.append(f"Image {rel.target_ref}: linked, not stored in the document")
            continue
        ext = _image_extension(rel.target_part.content_type)
        if ext is None:
            name = rel.target_part.partname.filename
            skipped.append(f"Image {name}: unsupported type {rel.target_part.content_type}")
            continue
        img_filename = f"img_{first_number + len(image_map)}.{ext}"
        images_dir.mkdir(parents=True, exist_ok=True)
        (images_dir / img_filename).write_bytes(rel.target_part.blob)
        image_map[rel.rId] = img_filename
    return image_map


def _convert_with_python_docx(
    source: Path, target_dir: Path, cfg: ConversionConfig, skipped: list[str]
) -> str | None:
    """Convert DOCX using python-docx - lightweight, no AI/ML dependencies."""
    try:
        doc = Document(str(source))
        images_dir = target_dir / f"{source.stem}_images"
        notes = _DocxNotes()
        context = _DocxContext(
            doc, doc.part, source.stem, _save_docx_images(doc.part, images_dir, skipped), notes
        )
        image_count = len(context.images)

        for kind, reltype in _DOCX_NOTE_PARTS.items():
            for rel in doc.part.rels.values():
                if rel.reltype != reltype or rel.is_external:
                    continue
                part = rel.target_part
                images = _save_docx_images(part, images_dir, skipped, image_count + 1)
                image_count += len(images)
                notes.contexts[kind] = _DocxContext(doc, part, source.stem, images, notes)
                for element in parse_xml(part.blob).findall(qn(f"w:{kind}")):
                    notes.elements[kind, element.get(qn("w:id"))] = element

        md_blocks = _docx_blocks(doc.element.body, context, cfg.show_progress)
        md_blocks.extend(notes.definitions())
        for name, tag in _DOCX_UNSUPPORTED.items():
            count = sum(1 for _ in doc.element.body.iter(tag))
            if count:
                skipped.append(f"{count} {name}{'s' if count > 1 else ''}: not supported")

        if image_count:
            logger.info("  Extracted %d image(s) to %s", image_count, images_dir)
        elif images_dir.exists():
            try:
                images_dir.rmdir()
            except OSError:
                pass

        body = "\n\n".join(md_blocks)
        return _yaml_frontmatter(source) + body
    except Exception as e:
        logger.error("python-docx conversion failed: %s", e)
        return None


def _docx_blocks(
    container: Any, context: _DocxContext, show_progress: bool = False
) -> list[str]:
    """Render the paragraphs and tables of a body, text box or note as Markdown blocks."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    md_blocks: list[str] = []
    list_counters: dict[tuple[str, int], int] = {}
    list_lines: list[str] = []

    def end_list() -> None:
        if list_lines:
            md_blocks.append("\n".join(list_lines))
            list_lines.clear()

    elements = list(_iter_docx_children(container))
    for element in tqdm(
        elements,
        desc="  Processing elements",
        unit="el",
        ncols=60,
        ascii=True,
        disable=not show_progress or len(elements) < 50,
    ):
        if element.tag == qn("w:tbl"):
            end_list()
            list_counters.clear()
            table = "\n".join(_docx_table_to_markdown(Table(element, context.doc), context))
            if table:
                md_blocks.append(table)
            continue
        if element.tag != qn("w:p"):
            continue

        para = Paragraph(element, context.doc)
        content = _extract_docx_paragraph_content(para, context).strip()
        if content:
            style_name = (para.style.name if para.style else "") or ""
            prefix = _DOCX_HEADING_PREFIXES.get(style_name, "")
            marker = "" if prefix else _docx_paragraph_marker(para, style_name, context.doc, list_counters)
            if marker:
                list_lines.append(f"{marker}{content}")
            else:
                end_list()
                list_counters.clear()
                md_blocks.append(f"{prefix}{content}")

        boxes = _docx_text_box_blocks(element, context)
        if boxes:
            end_list()
            md_blocks.extend(boxes)

    end_list()
    return md_blocks


def _docx_paragraph_marker(
    para: Any, style_name: str, doc: Any, counters: dict[tuple[str, int], int]
) -> str:
    """Return the list marker of a paragraph, or an empty string for plain text."""
    numbering = _paragraph_numbering(para)
    if numbering is not None:
        return "" if numbering[0] == "0" else _docx_list_marker(doc, *numbering, counters)
    if style_name.startswith("List Number"):
        key = (style_name, 0)
        counters[key] = counters.get(key, 0) + 1
        return f"{counters[key]}. "
    if style_name.startswith("List Bullet"):
        return "- "
    return ""


def _iter_docx_drawn(element: Any, tag: str) -> Iterator[Any]:
    """Yield outermost *tag* elements of a run's drawings, without entering text boxes.

    Word stores a newer drawing next to an older copy of it; only one of them is read.
    """
    for child in element:
        if child.tag == tag:
            yield child
        elif child.tag == _MC_ALTERNATE_CONTENT:
            if len(child):
                yield from _iter_docx_drawn(child[0], tag)
        elif child.tag != _TEXT_BOX_CONTENT:
            yield from _iter_docx_drawn(child, tag)


def _docx_text_box_blocks(paragraph: Any, context: _DocxContext) -> list[str]:
    """Render the text boxes anchored in a paragraph."""
    blocks: list[str] = []
    for child in _iter_docx_children(paragraph):
        if child.tag == qn("w:hyperlink"):
            blocks.extend(_docx_text_box_blocks(child, context))
        elif child.tag == qn("w:r"):
            for box in _iter_docx_drawn(child, _TEXT_BOX_CONTENT):
                blocks.extend(_docx_blocks(box, context))
    return blocks


def _paragraph_numbering(para: Any) -> tuple[str, int] | None:
    """Return (numId, level) from the paragraph or its styles; numId "0" means switched off."""
    sources = [para._element]
    style = para.style
    while style is not None and all(style.element is not seen for seen in sources):
        sources.append(style.element)
        style = style.base_style

    level: int | None = None
    for source in sources:
        num_pr = source.find(f"{qn('w:pPr')}/{qn('w:numPr')}")
        if num_pr is None:
            continue
        ilvl = num_pr.find(qn("w:ilvl"))
        if level is None and ilvl is not None:
            level = int(ilvl.get(qn("w:val"), 0))
        num_id = num_pr.find(qn("w:numId"))
        if num_id is not None:
            return num_id.get(qn("w:val"), "0"), level or 0
    return None


def _docx_num_fmt(doc: Any, num_id: str, level: int) -> str:
    try:
        numbering = doc.part.numbering_part.element
    except Exception:
        return "bullet"

    abstract_id = None
    for num in numbering.findall(qn("w:num")):
        if num.get(qn("w:numId")) == num_id:
            abs_el = num.find(qn("w:abstractNumId"))
            if abs_el is not None:
                abstract_id = abs_el.get(qn("w:val"))
            break
    if abstract_id is None:
        return "bullet"

    for absn in numbering.findall(qn("w:abstractNum")):
        if absn.get(qn("w:abstractNumId")) != abstract_id:
            continue
        for lvl in absn.findall(qn("w:lvl")):
            if lvl.get(qn("w:ilvl")) != str(level):
                continue
            fmt = lvl.find(qn("w:numFmt"))
            if fmt is not None:
                return str(fmt.get(qn("w:val"), "bullet"))
    return "bullet"


def _docx_list_marker(
    doc: Any,
    num_id: str,
    level: int,
    counters: dict[tuple[str, int], int],
) -> str:
    fmt = _docx_num_fmt(doc, num_id, level)
    indent = "  " * level
    numbered = {
        "decimal",
        "decimalZero",
        "upperRoman",
        "lowerRoman",
        "upperLetter",
        "lowerLetter",
        "ordinal",
    }
    if fmt not in numbered:
        return f"{indent}- "
    key = (num_id, level)
    for other_level in [lvl for (_, lvl) in list(counters) if lvl > level]:
        counters.pop((num_id, other_level), None)
    counters[key] = counters.get(key, 0) + 1
    n = counters[key]
    if fmt in {"decimal", "decimalZero", "ordinal"}:
        return f"{indent}{n}. "
    if fmt == "upperLetter":
        return f"{indent}{chr(ord('A') + (n - 1) % 26)}. "
    if fmt == "lowerLetter":
        return f"{indent}{chr(ord('a') + (n - 1) % 26)}. "
    if fmt == "upperRoman":
        return f"{indent}{_to_roman(n)}. "
    if fmt == "lowerRoman":
        return f"{indent}{_to_roman(n).lower()}. "
    return f"{indent}{n}. "


def _to_roman(n: int) -> str:
    values = (
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    )
    n = max(1, min(n, 3999))
    out = []
    for value, numeral in values:
        while n >= value:
            out.append(numeral)
            n -= value
    return "".join(out)


def _iter_docx_children(element: Any) -> Iterator[Any]:
    """Yield child elements in document order, looking through wrapper elements."""
    for child in element:
        if child.tag in _DOCX_WRAPPER_TAGS:
            yield from _iter_docx_children(child)
        else:
            yield child


@dataclass
class _DocxText:
    text: str
    bold: bool = False
    italic: bool = False


def _render_docx_text(pieces: list[_DocxText]) -> str:
    """Join pieces of text and mark the bold and italic ones."""
    # Word cuts text into arbitrary runs, so neighbours with the same style are joined first.
    merged: list[_DocxText] = []
    for piece in pieces:
        if not piece.text:
            continue
        previous = merged[-1] if merged else _DocxText("")
        same_style = (piece.bold, piece.italic) == (previous.bold, previous.italic)
        if merged and (same_style or not piece.text.strip()):
            previous.text += piece.text
        else:
            merged.append(_DocxText(piece.text, piece.bold, piece.italic))

    parts = []
    for index, piece in enumerate(merged):
        before = merged[index - 1].text[-1] if index else " "
        after = merged[index + 1].text[0] if index + 1 < len(merged) else " "
        marker = "*" * (2 * piece.bold + piece.italic)
        lines = piece.text.split("\n")
        for number, line in enumerate(lines):
            lines[number] = _emphasize(
                line,
                marker,
                before if number == 0 else " ",
                after if number == len(lines) - 1 else " ",
            )
        parts.append("\n".join(lines))
    return "".join(parts)


def _emphasize(text: str, marker: str, before: str, after: str) -> str:
    """Wrap text in a marker, which Markdown only accepts right next to the words."""
    leading = re.match(r"[\W_]*" if before.isalnum() else r"\s*", text)
    trailing = re.search(r"[\W_]*$" if after.isalnum() else r"\s*$", text)
    start = leading.end() if leading else 0
    end = trailing.start() if trailing else len(text)
    if not marker or start >= end:
        return text
    return f"{text[:start]}{marker}{text[start:end]}{marker}{text[end:]}"


def _docx_run_style(run: Any, para: Any) -> tuple[bool, bool]:
    """Return whether a run is bold and italic, looking through its styles."""
    in_heading = bool(para.style and para.style.name in _DOCX_HEADING_PREFIXES)
    # The look of a heading style is already expressed by the Markdown heading.
    styles = (run.style,) if in_heading else (run.style, para.style)

    def is_set(attribute: str) -> bool:
        value = getattr(run.font, attribute)
        for style in styles:
            while value is None and style is not None:
                value = getattr(style.font, attribute)
                style = style.base_style
        return bool(value)

    return is_set("bold") and not in_heading, is_set("italic")


def _format_docx_hyperlink(el: Any, para: Any, context: _DocxContext) -> str:
    text = _render_docx_text([
        piece
        for child in _iter_docx_children(el)
        if child.tag == qn("w:r")
        for piece in _format_docx_run(child, para, context)
    ])
    rel_id = el.get(qn("r:id"))
    url = ""
    if rel_id:
        try:
            url = context.part.rels[rel_id].target_ref
        except (KeyError, AttributeError):
            url = ""
    label = text.strip()
    if url and label:
        return text.replace(label, f"[{label}]({url})", 1)
    return text


def _format_docx_run(run_el: Any, para: Any, context: _DocxContext) -> list[_DocxText]:
    from docx.text.run import Run

    run = Run(run_el, context.doc)
    pieces: list[_DocxText] = []
    if run.text:
        pieces.append(_DocxText(run.text, *_docx_run_style(run, para)))
    for kind in _DOCX_NOTE_PARTS:
        for reference in run_el.findall(qn(f"w:{kind}Reference")):
            pieces.append(_DocxText(context.notes.reference(kind, reference.get(qn("w:id")))))
    for blip in _iter_docx_drawn(run_el, _BLIP):
        img_filename = context.images.get(blip.get(qn("r:embed")))
        if not img_filename:
            continue
        if pieces and not pieces[-1].text.endswith((" ", "\n")):
            pieces.append(_DocxText(" "))
        pieces.append(_DocxText(_markdown_image(context.stem, img_filename, img_filename) + " "))
    return pieces


def _extract_docx_paragraph_content(para: Any, context: _DocxContext) -> str:
    """Return paragraph content with images and hyperlinks in document order."""
    pieces: list[_DocxText] = []
    for child in _iter_docx_children(para._element):
        if child.tag == qn("w:hyperlink"):
            pieces.append(_DocxText(_format_docx_hyperlink(child, para, context)))
        elif child.tag == qn("w:r"):
            pieces.extend(_format_docx_run(child, para, context))
    return _render_docx_text(pieces)


def _docx_table_to_markdown(table: Any, context: _DocxContext) -> list[str]:
    """Convert a python-docx Table to markdown lines, handling merged cells and nested tables."""
    rows: list[list[str]] = []
    above: dict[int, str] = {}  # grid column -> text, for vertically merged cells

    for tr in _iter_docx_children(table._tbl):
        if tr.tag != qn("w:tr"):
            continue
        skipped = tr.find(f"{qn('w:trPr')}/{qn('w:gridBefore')}")
        cells = [""] * (int(skipped.get(qn("w:val"), 0)) if skipped is not None else 0)
        for tc in _iter_docx_children(tr):
            if tc.tag != qn("w:tc"):
                continue
            column = len(cells)
            if tc.vMerge == "continue":
                text = above.get(column, "")
            else:
                text = _docx_cell_to_markdown(tc, context)
            above[column] = text
            cells.append(text)
            cells.extend([""] * (tc.grid_span - 1))
        rows.append(cells)

    if not rows:
        return []

    col_count = max(map(len, rows))
    lines = ["| " + " | ".join(row + [""] * (col_count - len(row))) + " |" for row in rows]
    lines.insert(1, "| " + " | ".join(["---"] * col_count) + " |")
    return lines


def _docx_cell_to_markdown(tc: Any, context: _DocxContext) -> str:
    """Render one table cell: its paragraphs first, then any nested tables."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    paragraphs: list[str] = []
    nested: list[str] = []
    for child in _iter_docx_children(tc):
        if child.tag == qn("w:p"):
            paragraphs.append(
                _extract_docx_paragraph_content(Paragraph(child, context.doc), context).strip()
            )
            paragraphs.extend(_docx_text_box_blocks(child, context))
        elif child.tag == qn("w:tbl"):
            lines = _docx_table_to_markdown(Table(child, context.doc), context)
            nested.append(" ".join(lines))

    text = "\n".join(paragraphs).strip()
    if nested:
        text = " | ".join(part for part in (text, *nested) if part)
    return _escape_markdown_cell(text)
