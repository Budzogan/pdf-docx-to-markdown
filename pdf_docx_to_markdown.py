from __future__ import annotations

import argparse
import json
import logging
import os
import re
import stat
import sys
import time
from collections import Counter
from collections.abc import Iterator
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote

import pdfplumber  # For text + table extraction from PDFs
import pymupdf  # For image extraction from PDFs
from docx import Document  # python-docx - for DOCX conversion
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from tqdm import tqdm

__version__ = "1.1.0"

SUPPORTED_EXTENSIONS = {".docx", ".pdf"}
SKIP_DIR_NAMES = {
    ".git",
    ".mypy_cache",
    ".pytest_cache",
    ".ruff_cache",
    ".venv",
    "__pycache__",
    "md_output",
    "venv",
}
MIN_IMAGE_EDGE_PX = 20
_MIN_COLUMN_LINES = 3

# A word gap is measured against the font size; a fixed gap glues tightly set text together.
_WORD_OPTIONS = {"x_tolerance_ratio": 0.15}
_BULLET = re.compile(r"[•◦▪‣●○■□➢✓\uf0a7\uf0b7]\s")
_LIST_NUMBER = re.compile(r"(\(?\d{1,3}[.)]|\(?[a-z]\)|\[\d+\]|[-–—*])\s")
_SECTION_NUMBER = re.compile(r"\d{1,2}(\.\d+)*[.)]?\s+[^\W\d_a-z]")
_PAGE_OF_TOTAL = re.compile(r"(?:page\s+)?(\d+)\s*(?:of|/)\s*(\d+)", re.IGNORECASE)
_HYPHENS = "-\u2010\u00ad"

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

_SKIP_CONTENT_TYPES = {
    "image/x-emf",
    "image/x-wmf",
    "image/emf",
    "image/wmf",
    "application/x-msmetafile",
}

logger = logging.getLogger(__name__)


@dataclass
class ConversionConfig:
    """Configurable thresholds and limits for document conversion."""

    heading1_threshold: int = 6
    heading2_threshold: int = 3
    heading3_threshold: int = 2
    font_sample_pages: int = 20
    output_dir: Path | None = None
    show_progress: bool = True


_DEFAULT_CONFIG = ConversionConfig()


def _default_output_dir() -> Path:
    return Path.cwd() / "md_output"


def _source_size(source: Path) -> int:
    info = source.stat()
    if not stat.S_ISREG(info.st_mode):
        raise OSError(f"Not a regular file: {source}")
    return info.st_size


def _supported_file_type(source: Path) -> bool:
    if source.suffix.lower() in SUPPORTED_EXTENSIONS:
        return True
    logger.error(
        "Unsupported file type '%s'. Supported: %s",
        source.suffix,
        ", ".join(sorted(SUPPORTED_EXTENSIONS)),
    )
    return False


def convert_document_to_markdown(
    input_path: str | Path,
    output_dir: str | Path | None = None,
    config: ConversionConfig | None = None,
) -> str | None:
    cfg = config or _DEFAULT_CONFIG
    source = Path(input_path).expanduser().absolute()
    source_size = _source_size(source)
    if not _supported_file_type(source):
        return None

    if output_dir:
        effective_output = Path(output_dir).expanduser().resolve()
    elif cfg.output_dir:
        effective_output = cfg.output_dir.expanduser().resolve()
    else:
        effective_output = _default_output_dir()
    effective_output.mkdir(parents=True, exist_ok=True)

    file_size_mb = source_size / (1024 * 1024)
    logger.info(
        "\n%s\n  File    : %s\n  Size    : %.2f MB\n  Started : %s\n%s",
        "=" * 60,
        source.name,
        file_size_mb,
        datetime.now().strftime("%H:%M:%S"),
        "=" * 60,
    )

    t_start = time.time()

    if source.suffix.lower() == ".pdf":
        markdown_content = _convert_pdf(source, effective_output, cfg)
    else:
        logger.info("  Processing DOCX...")
        markdown_content = _convert_with_python_docx(source, effective_output, cfg)

    elapsed = time.time() - t_start

    if markdown_content is None:
        logger.error("  ERROR: Failed to convert %s.", source.name)
        return None

    md_path = effective_output / f"{source.stem}.md"
    md_path.write_text(markdown_content, encoding="utf-8")

    out_size_kb = md_path.stat().st_size / 1024
    mins, secs = divmod(int(elapsed), 60)
    time_str = f"{mins}m {secs}s" if mins else f"{secs:.1f}s"

    logger.info(
        "\n%s\n  DONE!\n  Output  : %s\n  Size    : %.1f KB\n  Time    : %s\n  Finished: %s\n%s\n",
        "=" * 60,
        md_path.name,
        out_size_kb,
        time_str,
        datetime.now().strftime("%H:%M:%S"),
        "=" * 60,
    )
    return str(md_path)


def _yaml_frontmatter(source: Path, extra: dict[str, Any] | None = None) -> str:
    filename = json.dumps(source.name, ensure_ascii=False)
    # YAML treats some Unicode characters that JSON stores literally as line breaks.
    filename = re.sub(
        r"[\x7f-\x9f\u2028\u2029\ud800-\udfff\ufffe\uffff]",
        lambda match: f"\\u{ord(match[0]):04x}",
        filename,
    )
    lines = ["---", f"source: {filename}"]
    if extra:
        for key, value in extra.items():
            lines.append(f"{key}: {value}")
    lines.append(f"extracted: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    lines.append("---")
    lines.append("")
    lines.append("")
    return "\n".join(lines)


def _markdown_image(stem: str, filename: str, alt: str) -> str:
    destination = quote(f"{stem}_images/{filename}", errors="surrogateescape")
    return f"![{alt}]({destination})"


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
    part: Any, images_dir: Path, first_number: int = 1
) -> dict[str, str]:
    """Write the images a document part refers to, and map relationship ids to filenames."""
    image_map: dict[str, str] = {}
    for rel in part.rels.values():
        if rel.reltype != RELATIONSHIP_TYPE.IMAGE or rel.is_external:
            continue
        ext = _image_extension(rel.target_part.content_type)
        if ext is None:
            logger.debug("Skipping unsupported DOCX image type %s", rel.target_part.content_type)
            continue
        img_filename = f"img_{first_number + len(image_map)}.{ext}"
        images_dir.mkdir(parents=True, exist_ok=True)
        (images_dir / img_filename).write_bytes(rel.target_part.blob)
        image_map[rel.rId] = img_filename
    return image_map


def _convert_with_python_docx(
    source: Path, target_dir: Path, cfg: ConversionConfig
) -> str | None:
    """Convert DOCX using python-docx - lightweight, no AI/ML dependencies."""
    try:
        doc = Document(str(source))
        images_dir = target_dir / f"{source.stem}_images"
        notes = _DocxNotes()
        context = _DocxContext(
            doc, doc.part, source.stem, _save_docx_images(doc.part, images_dir), notes
        )
        image_count = len(context.images)

        for kind, reltype in _DOCX_NOTE_PARTS.items():
            for rel in doc.part.rels.values():
                if rel.reltype != reltype or rel.is_external:
                    continue
                part = rel.target_part
                images = _save_docx_images(part, images_dir, image_count + 1)
                image_count += len(images)
                notes.contexts[kind] = _DocxContext(doc, part, source.stem, images, notes)
                for element in parse_xml(part.blob).findall(qn(f"w:{kind}")):
                    notes.elements[kind, element.get(qn("w:id"))] = element

        md_blocks = _docx_blocks(doc.element.body, context, cfg.show_progress)
        md_blocks.extend(notes.definitions())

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


def _format_docx_hyperlink(el: Any, context: _DocxContext) -> str:
    text = "".join(
        _format_docx_run(child, context)
        for child in _iter_docx_children(el)
        if child.tag == qn("w:r")
    )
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


def _format_docx_run(run_el: Any, context: _DocxContext) -> str:
    from docx.text.run import Run

    run = Run(run_el, context.doc)
    bits: list[str] = []
    if run.text:
        bits.append(run.text)
    for kind in _DOCX_NOTE_PARTS:
        for reference in run_el.findall(qn(f"w:{kind}Reference")):
            bits.append(context.notes.reference(kind, reference.get(qn("w:id"))))
    for blip in _iter_docx_drawn(run_el, _BLIP):
        img_filename = context.images.get(blip.get(qn("r:embed")))
        if not img_filename:
            continue
        if bits and not bits[-1].endswith((" ", "\n")):
            bits.append(" ")
        bits.append(_markdown_image(context.stem, img_filename, img_filename))
        bits.append(" ")
    return "".join(bits)


def _extract_docx_paragraph_content(para: Any, context: _DocxContext) -> str:
    """Return paragraph content with images and hyperlinks in document order."""
    parts: list[str] = []
    for child in _iter_docx_children(para._element):
        if child.tag == qn("w:hyperlink"):
            parts.append(_format_docx_hyperlink(child, context))
        elif child.tag == qn("w:r"):
            parts.append(_format_docx_run(child, context))
    return "".join(parts)


def _should_keep_image(base_image: dict[str, Any], width: int = 0, height: int = 0) -> bool:
    img_w = int(base_image.get("width") or width or 0)
    img_h = int(base_image.get("height") or height or 0)
    if img_w and img_h and (img_w < MIN_IMAGE_EDGE_PX or img_h < MIN_IMAGE_EDGE_PX):
        return False
    return True


def _unique_image_xrefs(image_list: list[Any]) -> list[Any]:
    seen: set[int] = set()
    unique: list[Any] = []
    for img_info in image_list:
        xref = img_info[0]
        if xref in seen:
            continue
        seen.add(xref)
        unique.append(img_info)
    return unique


def _with_transparency(image_doc: Any, base_image: dict[str, Any], xref: int) -> dict[str, Any]:
    """Return the image as PNG with its alpha channel, which PDF stores as a separate mask."""
    mask_xref = base_image.get("smask")
    if not mask_xref:
        return base_image
    try:
        mask = pymupdf.Pixmap(image_doc.extract_image(mask_xref)["image"])
        if mask.alpha or mask.n != 1:
            mask = pymupdf.Pixmap(pymupdf.csGRAY, pymupdf.Pixmap(mask, 0) if mask.alpha else mask)
        if min(mask.samples) == 255:  # fully opaque: keep the original file
            return base_image
        image = pymupdf.Pixmap(base_image["image"])
        if image.alpha:
            image = pymupdf.Pixmap(image, 0)
        if image.n != 3:
            image = pymupdf.Pixmap(pymupdf.csRGB, image)
        if (mask.width, mask.height) != (image.width, image.height):
            mask = pymupdf.Pixmap(mask, image.width, image.height, None)
        return {**base_image, "image": pymupdf.Pixmap(image, mask).tobytes("png"), "ext": "png"}
    except Exception as exc:
        logger.warning("Could not apply transparency to image xref=%s: %s", xref, exc)
        return base_image


def _extract_pdf_page_images(
    image_doc: Any,
    page: Any,
    page_num: int,
    images_dir: Path,
) -> tuple[list[tuple[_Box, str]], int]:
    """Return (position, filename) pairs and the count of images written."""
    page_imgs: list[tuple[_Box, str]] = []
    written = 0
    image_list = _unique_image_xrefs(page.get_images(full=True))
    for img_idx, img_info in enumerate(image_list):
        xref = img_info[0]
        width = int(img_info[2]) if len(img_info) > 2 else 0
        height = int(img_info[3]) if len(img_info) > 3 else 0
        if width and height and (width < MIN_IMAGE_EDGE_PX or height < MIN_IMAGE_EDGE_PX):
            logger.debug(
                "Skipping tiny PDF image xref=%s (%sx%s) on page %s",
                xref,
                width,
                height,
                page_num + 1,
            )
            continue
        try:
            base_image = image_doc.extract_image(xref)
        except Exception as exc:
            logger.warning(
                "Failed to extract image xref=%s on page %s: %s",
                xref,
                page_num + 1,
                exc,
            )
            continue
        if not base_image or not base_image.get("image"):
            continue
        if not _should_keep_image(base_image, width, height):
            logger.debug("Skipping decorative PDF image xref=%s on page %s", xref, page_num + 1)
            continue
        base_image = _with_transparency(image_doc, base_image, xref)
        ext = base_image.get("ext", "png")
        img_filename = f"page{page_num + 1}_img{img_idx + 1}.{ext}"
        images_dir.mkdir(parents=True, exist_ok=True)
        (images_dir / img_filename).write_bytes(base_image["image"])
        box: _Box = (0.0, 0.0, 0.0, 0.0)
        try:
            rects = page.get_image_rects(xref)
            if rects:
                box = (rects[0].x0, rects[0].y0, rects[0].x1, rects[0].y1)
        except Exception as exc:
            logger.debug("Could not get image rect xref=%s: %s", xref, exc)
            box = (0.0, page.rect.y1, 0.0, page.rect.y1)
        page_imgs.append((box, img_filename))
        written += 1
    return page_imgs, written


def _convert_pdf(
    source: Path, target_dir: Path, cfg: ConversionConfig
) -> str | None:
    """Extract text, tables, and images from PDF using pdfplumber + PyMuPDF."""
    try:
        images_dir = target_dir / f"{source.stem}_images"
        page_image_blocks: dict[int, list[tuple[_Box, str]]] = {}
        image_count = 0

        with pymupdf.open(str(source)) as image_doc:
            total_pages = len(image_doc)
            for page_num in tqdm(
                range(total_pages),
                desc="  [1/2] Extracting images",
                unit="pg",
                ncols=60,
                ascii=True,
                disable=not cfg.show_progress,
            ):
                page = image_doc[page_num]
                image_blocks, written = _extract_pdf_page_images(
                    image_doc, page, page_num, images_dir
                )
                page_image_blocks[page_num] = image_blocks
                image_count += written

        scanned_page_count = 0
        with pdfplumber.open(str(source)) as pdf:
            pages = [
                _read_pdf_page(page)
                for page in tqdm(
                    pdf.pages,
                    desc="  [2/2] Extracting text ",
                    unit="pg",
                    ncols=60,
                    total=total_pages,
                    ascii=True,
                    disable=not cfg.show_progress,
                )
            ]

        body_font_size = _detect_body_font_size(pages[: cfg.font_sample_pages])
        _remove_running_lines(pages, body_font_size + cfg.heading3_threshold)
        pages_blocks = [
            _layout_page(page, page_image_blocks.get(page_num, []), body_font_size, cfg)
            for page_num, page in enumerate(pages)
        ]
        vocabulary = _collect_vocabulary(pages_blocks)

        md_parts: list[str] = []
        for page_num, blocks in enumerate(pages_blocks):
            if blocks and all(isinstance(block, _PdfImage) for block in blocks):
                scanned_page_count += 1

            body = _pdf_blocks_to_markdown(blocks, source.stem, vocabulary)
            page_comment = f"<!-- Page {page_num + 1} -->"
            if not body.strip():
                continue
            md_parts.append(f"{page_comment}\n\n{body}".rstrip())

        if image_count > 0:
            logger.info("  Extracted %d image(s) to %s", image_count, images_dir)
        else:
            try:
                images_dir.rmdir()
            except OSError:
                pass

        if scanned_page_count > 0:
            pct = scanned_page_count / max(total_pages, 1) * 100
            logger.warning(
                "  WARNING: %d of %d page(s) (%.0f%%) appear to be scanned "
                "(images found but no extractable text).",
                scanned_page_count,
                total_pages,
                pct,
            )
            if scanned_page_count == total_pages:
                logger.warning(
                    "  This PDF seems to be fully scanned / image-based. "
                    "Consider using an OCR converter such as "
                    "https://github.com/Budzogan/pdf-image-ocr-to-markdown"
                )

        if not md_parts:
            logger.warning("No content extracted from %s", source.name)
            return _yaml_frontmatter(source, {"pages": total_pages})

        metadata = _yaml_frontmatter(source, {"pages": total_pages})
        return metadata + "\n\n---\n\n".join(md_parts)
    except Exception as e:
        logger.error("PDF extraction failed: %s", e)
        return None


_Box = tuple[float, float, float, float]  # x0, top, x1, bottom


@dataclass
class _PdfLine:
    """Words that share a baseline, from left to right."""

    words: list[dict[str, Any]]
    level: int = 0  # heading level, 0 for body text

    def __post_init__(self) -> None:
        self.words.sort(key=lambda word: word["x0"])
        self.x0: float = self.words[0]["x0"]
        self.x1: float = max(word["x1"] for word in self.words)
        widths: Counter[float] = Counter()
        for word in self.words:
            widths[word["size"]] += word["x1"] - word["x0"]
        self.size: float = widths.most_common(1)[0][0]
        # Superscripts and symbols should not shift the line.
        main = [word for word in self.words if word["size"] == self.size]
        self.top: float = min(word["top"] for word in main)
        self.bottom: float = max(word["bottom"] for word in main)

    @property
    def text(self) -> str:
        parts = [self.words[0]["text"]]
        for previous, word in zip(self.words, self.words[1:]):
            # A change of font size splits a word without a gap between the parts.
            touching = word["x0"] - previous["x1"] < 0.1 * min(word["size"], previous["size"])
            parts.append(word["text"] if touching else f" {word['text']}")
        return "".join(parts)


@dataclass
class _PdfParagraph:
    lines: list[_PdfLine]

    @property
    def level(self) -> int:
        return self.lines[0].level


@dataclass
class _PdfTable:
    box: _Box
    markdown: str


@dataclass
class _PdfImage:
    box: _Box
    filename: str


@dataclass
class _PdfPage:
    box: _Box
    words: list[dict[str, Any]]
    tables: list[_PdfTable]
    loose: list[str]  # text without a usable position, such as text running up the page


_PdfBlock = _PdfParagraph | _PdfTable | _PdfImage


def _inside(word: dict[str, Any], box: _Box) -> bool:
    x = (word["x0"] + word["x1"]) / 2
    y = (word["top"] + word["bottom"]) / 2
    return bool(box[0] <= x <= box[2] and box[1] <= y <= box[3])


def _read_pdf_page(page: Any) -> _PdfPage:
    """Read words and ruled tables. Table text is left out of the words."""
    tables: list[_PdfTable] = []
    try:
        found_tables = page.find_tables()
    except Exception as exc:
        logger.debug("Table detection failed: %s", exc)
        found_tables = []
    for table in found_tables:
        try:
            markdown = _table_to_markdown(table.extract(**_WORD_OPTIONS))
        except Exception as exc:
            logger.debug("Table extract failed: %s", exc)
            continue
        if markdown:
            tables.append(_PdfTable(table.bbox, markdown))

    try:
        found = page.extract_words(extra_attrs=["size"], return_chars=True, **_WORD_OPTIONS)
    except Exception as exc:
        logger.warning("Reading page %s without its layout: %s", page.page_number, exc)
        return _PdfPage(page.bbox, [], [], [page.extract_text() or ""])
    words = [
        _align_to_baseline(word)
        for word in found
        if not any(_inside(word, table.box) for table in tables)
    ]
    upright = [word for word in words if word.get("upright", True)]
    rotated = _read_rotated_text(page, tables) if len(upright) < len(words) else []
    return _PdfPage(page.bbox, upright, tables, rotated)


def _align_to_baseline(word: dict[str, Any]) -> dict[str, Any]:
    """Measure the height of a word from its baseline.

    Fonts disagree about their extent: math symbols can be reported a full line too low.
    """
    chars = word.pop("chars")
    if word.get("upright", True):
        baseline = chars[0]["top"] + chars[0]["y1"] - chars[0]["matrix"][5]
        word["top"] = baseline - 0.8 * word["size"]
        word["bottom"] = baseline + 0.2 * word["size"]
    return word


def _read_rotated_text(page: Any, tables: list[_PdfTable]) -> list[str]:
    """Read text set at 90 degrees, one string for each direction."""
    texts = []
    for direction, sign in (("btt", 1), ("ttb", -1)):

        def runs_this_way(obj: dict[str, Any], sign: int = sign) -> bool:
            return (
                obj["object_type"] == "char"
                and not obj["upright"]
                and obj["matrix"][1] * sign > 0
            )

        words = page.filter(runs_this_way).extract_words(
            char_dir_rotated=direction, **_WORD_OPTIONS
        )
        words = [
            word for word in words if not any(_inside(word, table.box) for table in tables)
        ]
        words.sort(key=lambda word: (round(word["x0"]) * sign, -word["top"] * sign))
        if words:
            texts.append(" ".join(word["text"] for word in words))
    return texts


def _detect_body_font_size(pages: list[_PdfPage]) -> int:
    """Return the most common font size, which is the size of the body text."""
    sizes = Counter(round(word["size"]) for page in pages for word in page.words)
    return sizes.most_common(1)[0][0] if sizes else 10


def _group_lines(words: list[dict[str, Any]]) -> list[_PdfLine]:
    """Group words into lines, from top to bottom."""
    # Large words go first, so that a superscript joins the line it belongs to.
    rows: list[tuple[float, float, list[dict[str, Any]]]] = []
    for word in sorted(words, key=lambda item: (-round(item["size"]), item["top"])):
        middle = (word["top"] + word["bottom"]) / 2
        height = word["bottom"] - word["top"]
        candidates = [
            row
            for row in rows
            if row[0] <= middle <= row[1] and height >= (row[1] - row[0]) / 2
        ]
        if candidates:
            nearest = min(candidates, key=lambda row: abs((row[0] + row[1]) / 2 - middle))
            nearest[2].append(word)
        else:
            rows.append((word["top"], word["bottom"], [word]))
    return sorted((_PdfLine(row[2]) for row in rows), key=lambda line: (line.top, line.x0))


def _remove_running_lines(pages: list[_PdfPage], heading_size: float) -> None:
    """Drop headers, footers and page numbers that recur in the page margins."""
    margins = [_margin_lines(page) for page in pages]
    repeating = _detect_repeating_lines(
        [[key for key, _ in lines] + [("side", text) for text in page.loose]
         for lines, page in zip(margins, pages)]
    )
    numbered = _detect_page_numbers(
        [[key for key, line in lines if line.size < heading_size] for lines in margins]
    )
    for index, (page, lines) in enumerate(zip(pages, margins)):
        dropped = {
            id(word)
            for key, line in lines
            if key in repeating or (index, key) in numbered
            for word in line.words
        }
        page.words = [word for word in page.words if id(word) not in dropped]
        page.loose = [text for text in page.loose if ("side", text) not in repeating]


def _margin_lines(page: _PdfPage) -> list[tuple[tuple[str, str], _PdfLine]]:
    """Return the lines in the top and bottom page margins."""
    _, top, _, bottom = page.box
    margin = min((bottom - top) / 10, 54)
    lines = []
    for line in _group_lines(page.words):
        if top <= line.top <= top + margin:
            lines.append((("top", line.text), line))
        elif bottom - margin <= line.top <= bottom:
            lines.append((("bottom", line.text), line))
    return lines


def _repeat_threshold(page_count: int) -> int:
    return max(3, (page_count + 1) // 2)


def _detect_repeating_lines(
    pages_lines: list[list[tuple[str, str]]],
) -> set[tuple[str, str]]:
    """Count each margin line once per page and keep top and bottom distinct."""
    candidates = Counter(
        line for lines in pages_lines for line in set(lines) if len(line[1]) >= 4
    )
    threshold = _repeat_threshold(len(pages_lines))
    return {line for line, count in candidates.items() if count >= threshold}


def _detect_page_numbers(
    pages_lines: list[list[tuple[str, str]]],
) -> set[tuple[int, tuple[str, str]]]:
    """Find margin lines that differ only in a number counting up with the pages."""
    found = set()
    counting: dict[tuple[str, str, str, int], set[tuple[int, tuple[str, str]]]] = {}
    for index, lines in enumerate(pages_lines):
        for position, text in lines:
            entry = (index, (position, text))
            total = _PAGE_OF_TOTAL.fullmatch(text)
            if total and (int(total[1]), int(total[2])) == (index + 1, len(pages_lines)):
                found.add(entry)
            for number in re.finditer(r"\d+", text):
                key = (position, text[: number.start()], text[number.end() :], int(number[0]) - index)
                counting.setdefault(key, set()).add(entry)
    threshold = _repeat_threshold(len(pages_lines))
    for entries in counting.values():
        if len(entries) >= threshold:
            found |= entries
    return found


def _layout_page(
    page: _PdfPage,
    images: list[tuple[_Box, str]],
    body_font_size: int,
    cfg: ConversionConfig,
) -> list[_PdfBlock]:
    """Return paragraphs, tables and images in reading order."""
    figures: list[_PdfTable | _PdfImage] = [*page.tables]
    figures.extend(_PdfImage(box, filename) for box, filename in images)

    regions = _split_regions(page.words, figures)
    lines_by_region = [_group_lines(words) for words, _ in regions]
    for lines in lines_by_region:
        for line in lines:
            line.level = _heading_level(line, body_font_size, cfg)
    pitch = _line_pitch(lines_by_region)

    blocks: list[_PdfBlock] = []
    for (_, region_figures), lines in zip(regions, lines_by_region):
        region_blocks = _region_blocks(lines, region_figures, pitch)
        if blocks and region_blocks and _continues(blocks[-1], region_blocks[0]):
            blocks[-1].lines.extend(region_blocks.pop(0).lines)  # type: ignore[union-attr]
        blocks.extend(region_blocks)
    for text in page.loose:
        x0, _, x1, bottom = page.box
        word = {"text": text, "x0": x0, "x1": x1, "top": bottom, "bottom": bottom, "size": 0}
        blocks.append(_PdfParagraph([_PdfLine([word])]))
    return blocks


def _heading_level(line: _PdfLine, body_font_size: int, cfg: ConversionConfig) -> int:
    sizes = [word["size"] for word in line.words]
    diff = round(sum(sizes) / len(sizes)) - body_font_size
    thresholds = (cfg.heading1_threshold, cfg.heading2_threshold, cfg.heading3_threshold)
    for level, threshold in enumerate(thresholds, start=1):
        if diff >= threshold:
            return level
    return 0


def _split_regions(
    words: list[dict[str, Any]], figures: list[_PdfTable | _PdfImage]
) -> list[tuple[list[dict[str, Any]], list[_PdfTable | _PdfImage]]]:
    """Split a page into regions that are each read from top to bottom."""
    segments = _split_at_gaps(_group_lines(words))
    gutter = _find_gutter(segments)
    if gutter is None:
        return [(words, figures)]

    # Full-width content separates bands, and each band is read left column first.
    items: list[tuple[float, float, float, Any]] = [
        (segment.top, segment.x0, segment.x1, segment) for segment in segments
    ]
    items.extend((figure.box[1], figure.box[0], figure.box[2], figure) for figure in figures)
    items.sort(key=lambda item: item[:3])

    regions: list[tuple[list[dict[str, Any]], list[_PdfTable | _PdfImage]]] = []
    full: tuple[list[Any], list[Any]] = ([], [])
    left: tuple[list[Any], list[Any]] = ([], [])
    right: tuple[list[Any], list[Any]] = ([], [])
    for _, x0, x1, item in items:
        if x1 <= gutter[1]:
            target = left
        elif x0 >= gutter[0]:
            target = right
        else:
            target = full
        if target is full:
            regions.extend((left, right))
            left, right = ([], []), ([], [])
        elif any(full):
            regions.append(full)
            full = ([], [])
            target = left if target is left else right
        if isinstance(item, _PdfLine):
            target[0].extend(item.words)
        else:
            target[1].append(item)
    regions.extend((full, left, right))
    return [region for region in regions if any(region)]


def _split_at_gaps(lines: list[_PdfLine]) -> list[_PdfLine]:
    """Split lines where the space is too wide to be a space between words."""
    segments = []
    for line in lines:
        current = [line.words[0]]
        for word in line.words[1:]:
            if word["x0"] - max(item["x1"] for item in current) > 0.9 * line.size:
                segments.append(_PdfLine(current))
                current = []
            current.append(word)
        segments.append(_PdfLine(current))
    return segments


def _find_gutter(segments: list[_PdfLine]) -> tuple[float, float] | None:
    """Return the empty strip between two text columns, or None for a single column."""
    if not segments:
        return None
    page_x0 = min(segment.x0 for segment in segments)
    page_x1 = max(segment.x1 for segment in segments)
    width = page_x1 - page_x0

    # The lines of the right column share a left edge near the middle of the page.
    edges = Counter(
        round(segment.x0)
        for segment in segments
        if page_x0 + 0.3 * width < segment.x0 < page_x0 + 0.7 * width
    )
    for edge, _ in edges.most_common(3):
        left = [segment for segment in segments if segment.x1 < edge - 1]
        right = [segment for segment in segments if segment.x0 >= edge - 1]
        if not left or not right:
            continue
        # Text fills most of its column. Table cells, labels and numbers do not.
        # One column may still hold mostly figure labels, with only a caption as text.
        left_text = [line for line in left if line.x1 - line.x0 > 0.6 * (edge - page_x0)]
        right_text = [line for line in right if line.x1 - line.x0 > 0.6 * (page_x1 - edge)]
        if min(len(left_text), len(right_text)) < _MIN_COLUMN_LINES:
            continue
        if max(_filled_share(left, left_text), _filled_share(right, right_text)) < 0.5:
            continue
        if min(left_text[-1].bottom, right_text[-1].bottom) <= max(left_text[0].top, right_text[0].top):
            continue
        return max(line.x1 for line in left_text), edge - 1
    return None


def _filled_share(lines: list[_PdfLine], text_lines: list[_PdfLine]) -> float:
    return sum(line.x1 - line.x0 for line in text_lines) / sum(line.x1 - line.x0 for line in lines)


def _line_pitch(regions: list[list[_PdfLine]]) -> float:
    """Return the usual distance between two lines of body text."""
    pitches = Counter(
        round((line.top - previous.top) * 2) / 2
        for lines in regions
        for previous, line in zip(lines, lines[1:])
        if not (line.level or previous.level) and line.top - previous.top > line.size / 2
    )
    if not pitches:
        return 0.0
    most = max(pitches.values())
    return min(pitch for pitch, count in pitches.items() if count == most)


def _region_blocks(
    lines: list[_PdfLine], figures: list[_PdfTable | _PdfImage], pitch: float
) -> list[_PdfBlock]:
    """Order the content of one region and join its lines into paragraphs."""
    blocks: list[_PdfBlock] = []
    remaining = sorted(figures, key=lambda figure: figure.box[1])
    run: list[_PdfLine] = []
    region_x0 = min((line.x0 for line in lines), default=0.0)
    region_x1 = max((line.x1 for line in lines), default=0.0)

    def end_run() -> None:
        if run:
            blocks.extend(_split_run(run, region_x0, region_x1))
            run.clear()

    for line in lines:
        while remaining and remaining[0].box[1] <= line.top:
            end_run()
            blocks.append(remaining.pop(0))
        if run and not _same_run(run[-1], line, pitch):
            end_run()
        run.append(line)
    end_run()
    blocks.extend(remaining)
    return blocks


def _same_run(previous: _PdfLine, line: _PdfLine, pitch: float) -> bool:
    """Tell whether two lines have the same style and ordinary line spacing."""
    if line.level != previous.level or abs(line.size - previous.size) > 0.7:
        return False
    distance = line.top - previous.top
    if line.level:
        return distance <= 1.6 * line.size
    return distance <= 1.25 * pitch + 0.5 and line.top - previous.bottom <= 1.6 * line.size


def _split_run(
    run: list[_PdfLine], region_x0: float, region_x1: float
) -> list[_PdfParagraph]:
    """Split evenly spaced lines where the text shows that a new paragraph starts."""
    region_width = region_x1 - region_x0
    right_edge = max(line.x1 for line in run)
    if right_edge - min(line.x0 for line in run) < 0.5 * region_width:
        # Short lines, such as an address, were not wrapped at their own longest line.
        right_edge = region_x1
    paragraphs = [_PdfParagraph([run[0]])]
    for line in run[1:]:
        current = paragraphs[-1]
        if line.level:
            starts_new = _starts_new_heading(current.lines[-1], line, region_width)
        else:
            starts_new = _starts_new_paragraph(current.lines, line, right_edge)
        if starts_new:
            paragraphs.append(_PdfParagraph([line]))
        else:
            current.lines.append(line)
    return paragraphs


def _starts_new_heading(previous: _PdfLine, line: _PdfLine, region_width: float) -> bool:
    if _SECTION_NUMBER.match(line.text):
        return True
    # A heading wraps when it uses a good part of the width or the next word does not fit.
    width = previous.x1 - previous.x0
    return width < 0.5 * region_width and width + _space_needed(line) < region_width


def _space_needed(line: _PdfLine) -> float:
    """Return the room the first word of a line would have needed on the line before."""
    word = line.words[0]
    return float(word["x1"] - word["x0"] + 0.8 * line.size)


def _starts_new_paragraph(
    paragraph: list[_PdfLine], line: _PdfLine, right_edge: float
) -> bool:
    previous = paragraph[-1]
    text, previous_text = line.text, previous.text
    ends_sentence = previous_text.endswith((".", "!", "?", ":", ";", ".”", '."', ".)"))
    first_text = paragraph[0].text
    in_list = bool(_BULLET.match(first_text) or _LIST_NUMBER.match(first_text))
    if _is_table_row(previous) or _is_table_row(line):
        return True
    if _BULLET.match(text) or (_LIST_NUMBER.match(text) and (ends_sentence or in_list)):
        return True

    # Lines are filled as far as possible, so a line with room for the next word was ended on purpose.
    if previous.x1 + _space_needed(line) < right_edge and not _continues_sentence(previous_text, text):
        return True

    centred = abs((previous.x0 + previous.x1) - (line.x0 + line.x1)) < 4
    if len(paragraph) < 2 or centred:
        return False
    return abs(line.x0 - paragraph[1].x0) > 0.8 * line.size


def _is_table_row(line: _PdfLine) -> bool:
    """Tell whether a gap wider than any word space divides the line, as in a table without rules."""
    return any(
        word["x0"] - previous["x1"] > 2 * line.size
        for previous, word in zip(line.words, line.words[1:])
    )


def _continues_sentence(previous: str, text: str) -> bool:
    return text[:1].islower() and not previous.endswith((".", "!", "?", ":", ";"))


def _continues(previous: _PdfBlock, block: _PdfBlock) -> bool:
    """Tell whether a paragraph runs on from the bottom of one column to the next."""
    if not isinstance(previous, _PdfParagraph) or not isinstance(block, _PdfParagraph):
        return False
    last, first = previous.lines[-1], block.lines[0]
    return (
        not (last.level or first.level)
        and abs(last.size - first.size) <= 0.7
        and _continues_sentence(last.text, first.text)
    )


def _collect_vocabulary(pages_blocks: list[list[_PdfBlock]]) -> set[str]:
    """Collect the words of the document, leaving out those cut by a line end."""
    vocabulary = set()
    for blocks in pages_blocks:
        for block in blocks:
            if not isinstance(block, _PdfParagraph):
                continue
            cut = False
            for line in block.lines:
                tokens = line.text.split()
                start, cut = int(cut), tokens[-1].endswith(tuple(_HYPHENS))
                for token in tokens[start : len(tokens) - int(cut)]:
                    vocabulary.add(token.strip(".,;:!?()[]\"'“”‘’").lower())
    return vocabulary


def _join_lines(lines: list[str], vocabulary: set[str]) -> str:
    """Join the lines of a paragraph and mend words hyphenated at a line end."""
    text = lines[0]
    for line in lines[1:]:
        if not re.search(rf"\w[{_HYPHENS}]$", text) or not line[0].isalnum():
            text = f"{text} {line}"
        elif text[-1] == "\u00ad" or _is_hyphenation(text, line, vocabulary):
            text = text[:-1] + line
        else:
            text += line
    return text


def _is_hyphenation(text: str, line: str, vocabulary: set[str]) -> bool:
    """Tell a hyphen added at a line end from one that belongs to the word."""
    before = re.split(r"[^\w-]", text[:-1])[-1].lower()
    head = before.split("-")[-1]
    tail = re.match(r"\w+", line)
    if not line[0].islower() or tail is None or len(head) < 2 or not head.isalpha():
        return False
    if head + tail[0] in vocabulary:
        return True
    if "-" in before or line[tail.end() :].startswith("-") or f"{head}-{tail[0]}" in vocabulary:
        return False
    # Two complete words make a compound, such as "well-known".
    return not (min(len(head), len(tail[0])) > 3 and {head, tail[0]} <= vocabulary)


def _pdf_blocks_to_markdown(
    blocks: list[_PdfBlock], source_stem: str, vocabulary: set[str]
) -> str:
    parts = []
    for block in blocks:
        if isinstance(block, _PdfTable):
            parts.append(block.markdown)
        elif isinstance(block, _PdfImage):
            parts.append(_markdown_image(source_stem, block.filename, "Image"))
        else:
            text = _join_lines([line.text for line in block.lines], vocabulary)
            parts.append(f"{'#' * block.level} {text}" if block.level else text)
    return "\n\n".join(parts)


def _table_to_markdown(table: list[list[str | None]] | None) -> str:
    """Convert a pdfplumber table (list of lists) to markdown table format."""
    if not table or not any(cell is not None and str(cell).strip() for row in table for cell in row):
        return ""

    width = max(map(len, table))
    lines = []
    for row in table:
        cells = [_escape_markdown_cell(cell) for cell in row] + [""] * (width - len(row))
        lines.append("| " + " | ".join(cells) + " |")
    lines.insert(1, "| " + " | ".join(["---"] * width) + " |")

    return "\n".join(lines)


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


def _escape_markdown_cell(cell: str | None) -> str:
    """Normalize table cell content so it renders safely in Markdown tables."""
    if cell is None:
        return ""

    text = str(cell).replace("\r\n", "\n").replace("\r", "\n").strip()
    text = text.replace("\\", "\\\\")
    text = text.replace("\n", "<br>")
    text = text.replace("|", "\\|")
    return text


def _collect_files(
    root: Path, recursive: bool = False, output_dir: Path | None = None
) -> list[Path]:
    """Collect convertible files from *root*, optionally recursing."""
    files = []
    for folder, subdirs, names in os.walk(root, onerror=logger.warning):
        directory = Path(folder)
        subdirs[:] = [
            name for name in subdirs
            if recursive
            and name not in SKIP_DIR_NAMES
            and not name.startswith(".")
            and directory / name != output_dir
        ]
        for name in names:
            path = directory / name
            if (
                not name.startswith("~$")
                and path.suffix.lower() in SUPPORTED_EXTENSIONS
                and path.is_file()
            ):
                files.append(path)
    return sorted(files)


def _batch_collisions(jobs: list[tuple[Path, Path]]) -> set[Path]:
    """Find documents whose output paths overlap with another document or folder."""
    stems = Counter(str(target / source.stem).casefold() for source, target in jobs)
    directories = {
        str(directory).casefold()
        for _, target in jobs
        for directory in (target, *target.parents)
    }
    return {
        source for source, target in jobs
        if stems[str(target / source.stem).casefold()] > 1
        or str(target / f"{source.stem}.md").casefold() in directories
        or str(target / f"{source.stem}_images").casefold() in directories
    }


def _process_cli_file(
    source: Path, target: Path, cfg: ConversionConfig, dry_run: bool
) -> bool:
    try:
        if not dry_run:
            return convert_document_to_markdown(source, target, config=cfg) is not None

        size_mb = _source_size(source) / (1024 * 1024)
        if not _supported_file_type(source):
            return False
        logger.info(
            "  [dry-run] Would convert: %s -> %s (%.2f MB)",
            source,
            target / f"{source.stem}.md",
            size_mb,
        )
        return True
    except OSError as exc:
        logger.error("Could not convert %s: %s", source, exc)
        return False


def _should_prompt_between_files(assume_yes: bool) -> bool:
    if assume_yes:
        return False
    isatty = getattr(sys.stdin, "isatty", None)
    return bool(isatty and isatty())


def _prompt_continue(next_name: str, remaining: int) -> bool:
    print(f"  Next: {next_name}  ({remaining} file(s) remaining)")
    try:
        answer = input("  Continue? [Y/n]: ").strip().lower()
    except EOFError:
        return False
    return answer in {"", "y", "yes"}


def _build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pdf-docx-to-markdown",
        description="Convert PDF and DOCX files to clean Markdown.",
    )
    parser.add_argument(
        "file",
        nargs="?",
        help="Path to a single .pdf or .docx file to convert. "
        "If omitted, all supported files in the current directory are converted.",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        default=None,
        help="Directory for the generated .md files (default: ./md_output/).",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="In batch mode, convert subdirectories and preserve their paths in the output.",
    )
    parser.add_argument(
        "-n",
        "--dry-run",
        action="store_true",
        help="Preview input and output paths without writing files.",
    )
    parser.add_argument(
        "-y",
        "--yes",
        action="store_true",
        help="Do not prompt between files in batch mode.",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Enable debug-level logging.",
    )
    parser.add_argument(
        "-q",
        "--quiet",
        action="store_true",
        help="Suppress all output except errors.",
    )
    parser.add_argument(
        "--h1-threshold",
        type=int,
        default=6,
        metavar="PT",
        help="Font-size difference (in pt) above body text to classify as H1 (default: 6).",
    )
    parser.add_argument(
        "--h2-threshold",
        type=int,
        default=3,
        metavar="PT",
        help="Font-size difference (in pt) above body text to classify as H2 (default: 3).",
    )
    parser.add_argument(
        "--h3-threshold",
        type=int,
        default=2,
        metavar="PT",
        help="Font-size difference (in pt) above body text to classify as H3 (default: 2).",
    )
    parser.add_argument(
        "--font-sample-pages",
        type=int,
        default=20,
        metavar="N",
        help="Max pages sampled for body font-size detection (default: 20).",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _build_argument_parser()
    args = parser.parse_args(argv)

    if args.quiet:
        log_level = logging.ERROR
    elif args.verbose:
        log_level = logging.DEBUG
    else:
        log_level = logging.INFO

    logging.basicConfig(level=log_level, format="%(message)s")

    cfg = ConversionConfig(
        heading1_threshold=args.h1_threshold,
        heading2_threshold=args.h2_threshold,
        heading3_threshold=args.h3_threshold,
        font_sample_pages=args.font_sample_pages,
        show_progress=not args.quiet,
    )

    try:
        return _run_cli(args, cfg)
    except KeyboardInterrupt:
        logger.error("Stopped by user.")
        return 130
    except OSError as exc:
        logger.error("Conversion failed: %s", exc)
        return 1


def _run_cli(args: argparse.Namespace, cfg: ConversionConfig) -> int:
    output_dir = Path(args.output_dir).expanduser().resolve() if args.output_dir else _default_output_dir()
    batch_start = time.time()
    batch_root = Path.cwd()

    if args.file:
        source = Path(args.file).expanduser().absolute()
        return 0 if _process_cli_file(source, output_dir, cfg, args.dry_run) else 1

    files = _collect_files(batch_root, recursive=args.recursive, output_dir=output_dir)
    if not files:
        logger.info("No .docx or .pdf files found in %s", batch_root)
        return 0

    jobs = [(source, output_dir / source.parent.relative_to(batch_root)) for source in files]
    collisions = _batch_collisions(jobs)
    for source, target in jobs:
        if source in collisions:
            logger.error(
                "Output path conflict for %s (destination %s). Rename the source or convert it separately with -o.",
                source.relative_to(batch_root),
                target / f"{source.stem}.md",
            )
    jobs = [(source, target) for source, target in jobs if source not in collisions]

    logger.info("\nFound %d file(s) to convert.", len(jobs))
    ok, failed = 0, len(collisions)
    prompt = not (args.quiet or args.dry_run) and _should_prompt_between_files(args.yes)

    for i, (source, target) in enumerate(jobs):
        if _process_cli_file(source, target, cfg, args.dry_run):
            ok += 1
        else:
            failed += 1

        if i < len(jobs) - 1 and prompt:
            remaining = len(jobs) - i - 1
            if not _prompt_continue(str(jobs[i + 1][0].relative_to(batch_root)), remaining):
                print("\n  Stopped by user.")
                break

    if args.dry_run:
        logger.info("\n[dry-run] %d ready, %d failed", ok, failed)
        return 1 if failed else 0

    total_elapsed = time.time() - batch_start
    mins, secs = divmod(int(total_elapsed), 60)
    time_str = f"{mins}m {secs}s" if mins else f"{secs:.1f}s"
    logger.info(
        "\n%s\n  ALL DONE - %d converted, %d failed\n  Total time: %s\n%s\n",
        "#" * 60,
        ok,
        failed,
        time_str,
        "#" * 60,
    )
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
