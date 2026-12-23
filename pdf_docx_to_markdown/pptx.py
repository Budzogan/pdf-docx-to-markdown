"""Convert PowerPoint presentations with python-pptx."""

from __future__ import annotations

import logging
from collections.abc import Iterator
from dataclasses import dataclass
from itertools import groupby
from pathlib import Path
from typing import Any

from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.datetime import from_excel
from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from tqdm import tqdm

from .number_format import format_value
from .shared import (
    ConversionConfig,
    _escape_markdown_cell,
    _ImageFiles,
    _markdown_link,
    _plural,
    _render_styled_text,
    _StyledText,
    _yaml_frontmatter,
)

logger = logging.getLogger(__name__)

_MC_ALTERNATE_CONTENT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
_EQUATION = "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"
_SMART_ART = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds"
_CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chart}chart"

_SHAPES = {qn(f"p:{name}") for name in ("sp", "pic", "graphicFrame", "grpSp", "contentPart")}
_TITLES = ("title", "ctrTitle")
_REPEATED = ("dt", "ftr", "sldNum", "hdr")  # date, footer, slide number and header
_BULLETS = {qn("a:buNone"): "", qn("a:buChar"): "-", qn("a:buBlip"): "-", qn("a:buAutoNum"): "1."}
_VIDEO = (qn("a:videoFile"), qn("a:quickTimeFile"))
_AUDIO = (qn("a:audioFile"), qn("a:wavAudioFile"), qn("a:audioCd"))


def _is_true(value: str | None) -> bool:
    return value in ("1", "true")


def _iter_shapes(container: Any) -> Iterator[Any]:
    """Yield the shapes of a slide or group; only the newest version of each is read."""
    for child in container:
        if child.tag == _MC_ALTERNATE_CONTENT:
            if len(child):
                yield from _iter_shapes(child[0])
        elif child.tag in _SHAPES:
            yield child


def _placeholder(shape: Any) -> tuple[str, str] | None:
    """Return the kind and number of a placeholder, or None for an ordinary shape."""
    element = shape.find(f"{qn('p:nvSpPr')}/{qn('p:nvPr')}/{qn('p:ph')}")
    if element is None:
        element = next(shape.iterchildren(qn("p:nvPicPr"), qn("p:nvGraphicFramePr")), shape)
        element = element.find(f"{qn('p:nvPr')}/{qn('p:ph')}")
    return None if element is None else (element.get("type", "obj"), element.get("idx", "0"))


def _find_placeholder(container: Any, kind: str, number: str | None) -> Any:
    """Find a placeholder by its number, or else by its kind."""
    same_kind = None
    for shape in container.shapes._spTree.iterchildren(qn("p:sp"), qn("p:pic")):
        other = _placeholder(shape)
        if other is None:
            continue
        # LibreOffice leaves out numbers, so a number alone does not tell a title from a body.
        if other[1] == number and (other[0] in _TITLES) == (kind in _TITLES):
            return shape
        if other[0] == kind and same_kind is None:
            same_kind = shape
    return same_kind


def _inherited_shapes(shape: Any, slide: Any) -> list[Any]:
    """Return the placeholders of the layout and the master that a shape takes its look from."""
    own = _placeholder(shape)
    if own is None:
        return []
    kind = "title" if own[0] in _TITLES else own[0] if own[0] in _REPEATED else "body"
    layout = slide.slide_layout
    parents = (_find_placeholder(layout, *own), _find_placeholder(layout.slide_master, kind, None))
    return [parent for parent in parents if parent is not None]


@dataclass
class _Box:
    """A shape and its place on the slide or in its group."""

    shape: Any
    left: int = 0
    top: int = 0
    height: int = 0


def _reading_order(container: Any, slide: Any) -> list[Any]:
    """Return shapes from top to bottom, and from left to right where they stand side by side."""
    boxes = []
    for shape in _iter_shapes(container):
        box = _Box(shape)
        for source in (shape, *_inherited_shapes(shape, slide)):
            frame = source.find(f"{qn('p:spPr')}/{qn('a:xfrm')}")
            if frame is None:
                frame = source.find(f"{qn('p:grpSpPr')}/{qn('a:xfrm')}")
            if frame is None:
                frame = source.find(qn("p:xfrm"))
            if frame is None:
                continue
            offset, size = frame.find(qn("a:off")), frame.find(qn("a:ext"))
            if offset is not None and size is not None:
                box = _Box(shape, int(offset.get("x")), int(offset.get("y")), int(size.get("cy")))
                break
        boxes.append(box)

    boxes.sort(key=lambda box: (box.top, box.left))
    rows: list[list[_Box]] = []
    for box in boxes:
        # Boxes placed by hand next to each other rarely start at exactly the same height.
        if rows and box.top - rows[-1][0].top <= min(box.height, rows[-1][0].height) / 2:
            rows[-1].append(box)
        else:
            rows.append([box])
    return [box.shape for row in rows for box in sorted(row, key=lambda box: box.left)]


def _table_to_markdown(rows: list[list[str]]) -> str:
    width = max(map(len, rows), default=0)
    if not any(cell for row in rows for cell in row):
        return ""
    lines = ["| " + " | ".join(row + [""] * (width - len(row))) + " |" for row in rows]
    lines.insert(1, "| " + " | ".join(["---"] * width) + " |")
    return "\n".join(lines)


class _SlideReader:
    """Turns one slide into Markdown blocks."""

    def __init__(self, slide: Any, number: int, defaults: Any, images: _ImageFiles) -> None:
        self.slide = slide
        self.part = slide.part  # the notes have their own part, and with it their own links
        self.where = f"Slide {number}"
        self.defaults = defaults
        self.images = images
        self.left_out: dict[str, int] = {}
        self.title = ""

    def read(self) -> list[str]:
        tree = self.slide.shapes._spTree
        blocks: list[str] = []
        for shape in _reading_order(tree, self.slide):
            blocks.extend(self._shape(shape))
        if self.slide._element.find(f"{qn('p:cSld')}/{qn('p:bg')}//{qn('a:blip')}") is not None:
            self._leave_out("background image")
        for relation in self.part.rels.values():
            if not relation.is_external and relation.reltype.endswith("/comments"):
                comments = parse_xml(relation.target_part.blob)
                self._leave_out("comment", sum(1 for item in comments if str(item.tag).endswith("}cm")))
        if self.title:
            blocks.insert(0, f"## {self.title}")
        return blocks + self._notes()

    def _notes(self) -> list[str]:
        if not self.slide.has_notes_slide:
            return []
        notes = self.slide.notes_slide
        self.part = notes.part
        blocks: list[str] = []
        for shape in _iter_shapes(notes.shapes._spTree):
            placeholder = _placeholder(shape)
            body = shape.find(qn("p:txBody"))
            # The other shapes of a notes page show the slide, the date and the page number.
            if body is not None and placeholder and placeholder[0] == "body":
                blocks.extend(self._text(body, []))
        return ["### Notes", *blocks] if blocks else []

    def _leave_out(self, name: str, count: int = 1) -> None:
        self.left_out[name] = self.left_out.get(name, 0) + count

    def report(self) -> list[str]:
        return [
            f"{self.where}: {_plural(count, name)}, not supported"
            for name, count in self.left_out.items()
            if count
        ]

    def _shape(self, shape: Any) -> list[str]:
        properties = shape.find(f"*/{qn('p:cNvPr')}")
        if properties is not None and _is_true(properties.get("hidden")):
            self._leave_out("hidden object")
            return []
        if shape.tag == qn("p:grpSp"):
            return [
                block for child in _reading_order(shape, self.slide) for block in self._shape(child)
            ]
        if shape.tag == qn("p:contentPart"):
            self._leave_out("ink drawing")
            return []
        if shape.tag == qn("p:graphicFrame"):
            return self._graphic_frame(shape)

        link = "" if properties is None else self._url(properties.find(qn("a:hlinkClick")))
        if shape.tag == qn("p:pic"):
            return self._picture(shape, properties, link)

        placeholder = _placeholder(shape)
        if placeholder and placeholder[0] in _REPEATED:
            return []
        blocks = []
        fill = shape.find(f"{qn('p:spPr')}/{qn('a:blipFill')}/{qn('a:blip')}")
        image = None if fill is None else self._image(fill, "")
        if image:
            blocks.append(image)
        body = shape.find(qn("p:txBody"))
        if body is None:
            return blocks
        equations = sum(1 for _ in body.iter(_EQUATION))
        if equations:
            self._leave_out("equation", equations)
        styles = self._styles(shape, body, placeholder)
        if placeholder and placeholder[0] in _TITLES and not self.title:
            lines = [self._paragraph(paragraph, styles, link, True) for paragraph in body.iter(qn("a:p"))]
            self.title = " ".join(" ".join(lines).split())
            return blocks
        return blocks + self._text(body, styles, link)

    def _picture(self, shape: Any, properties: Any, link: str) -> list[str]:
        media = shape.find(f"{qn('p:nvPicPr')}/{qn('p:nvPr')}")
        for element in media if media is not None else ():
            if element.tag in _AUDIO:
                self._leave_out("audio clip")
                return []  # its picture is only a loudspeaker
            if element.tag in _VIDEO:
                self._leave_out("video")
                address = self._url(element, "r:link")
                link = link or (address if address.startswith("http") else "")
        blip = shape.find(f"{qn('p:blipFill')}/{qn('a:blip')}")
        description = " ".join(properties.get("descr", "").split()) if properties is not None else ""
        image = None if blip is None else self._image(blip, description)
        if not image:
            return []
        return [f"[{image}]{_markdown_link('', link)[2:]}" if link else image]

    def _image(self, blip: Any, description: str) -> str | None:
        relation = self.part.rels.get(blip.get(qn("r:embed")) or blip.get(qn("r:link")))
        if relation is None:
            return None
        if relation.is_external:
            self.images.skipped.append(
                f"{self.where}: image {relation.target_ref}, linked, not stored in the presentation"
            )
            return None
        image = relation.target_part
        alt = description.replace("[", "(").replace("]", ")")
        return self.images.markdown(
            str(image.partname), image.content_type, lambda: bytes(image.blob), self.where, alt
        )

    def _graphic_frame(self, frame: Any) -> list[str]:
        table = frame.find(f"{qn('a:graphic')}/{qn('a:graphicData')}/{qn('a:tbl')}")
        if table is not None:
            markdown = self._table(table)
            return [markdown] if markdown else []
        chart = next(frame.iter(_CHART), None)
        if chart is not None:
            relation = self.part.rels.get(chart.get(qn("r:id")))
            blocks = [] if relation is None else _chart_blocks(parse_xml(relation.target_part.blob))
            if not blocks:
                self._leave_out("empty chart")
            return blocks
        if next(frame.iter(_SMART_ART), None) is not None:
            self._leave_out("SmartArt diagram")
        elif next(frame.iter(qn("p:oleObj")), None) is not None:
            self._leave_out("embedded object")
        elif "chartex" in frame.find(f"{qn('a:graphic')}/{qn('a:graphicData')}").get("uri", ""):
            self._leave_out("new-style chart")
        else:
            self._leave_out("unknown object")
        return []

    def _table(self, table: Any) -> str:
        rows: list[list[str]] = []
        for row in table.iterchildren(qn("a:tr")):
            cells: list[str] = []
            for column, cell in enumerate(row.iterchildren(qn("a:tc"))):
                body = cell.find(qn("a:txBody"))
                if _is_true(cell.get("hMerge")):
                    text = ""
                elif _is_true(cell.get("vMerge")) and rows:
                    text = rows[-1][column] if column < len(rows[-1]) else ""
                else:
                    text = "" if body is None else _escape_markdown_cell("\n".join(self._text(body, [])))
                cells.append(text)
            rows.append(cells)
        return _table_to_markdown(rows)

    def _styles(self, shape: Any, body: Any, placeholder: tuple[str, str] | None) -> list[Any]:
        """Return the list styles that apply to a text, the nearest first."""
        styles = [body.find(qn("a:lstStyle"))]
        if placeholder is None:
            styles.append(self.defaults)
        else:
            for parent in _inherited_shapes(shape, self.slide):
                styles.append(parent.find(f"{qn('p:txBody')}/{qn('a:lstStyle')}"))
            name = "p:titleStyle" if placeholder[0] in _TITLES else "p:bodyStyle"
            master = self.slide.slide_layout.slide_master._element
            styles.append(master.find(f"{qn('p:txStyles')}/{qn(name)}"))
        return [style for style in styles if style is not None]

    def _text(self, body: Any, styles: list[Any], link: str = "") -> list[str]:
        """Render paragraphs as text blocks and lists."""
        blocks: list[str] = []
        items: list[str] = []
        open_levels: list[tuple[int, int, int]] = []  # level, number of the item, width of its marker

        def end_list() -> None:
            if items:
                blocks.append("\n".join(items))
                items.clear()
            open_levels.clear()

        for paragraph in body.iterchildren(qn("a:p")):
            text = self._paragraph(paragraph, styles, link).strip()
            if not text:
                continue
            level, properties = _paragraph_level(paragraph, styles)
            bullet = next(
                (child for source in properties for child in source if child.tag in _BULLETS), None
            )
            marker = "" if bullet is None else _BULLETS[bullet.tag]
            if not marker:
                end_list()
                blocks.append(text)
                continue

            number = 0
            while open_levels and open_levels[-1][0] >= level:
                last_level, last_number, _ = open_levels.pop()
                number = last_number if last_level == level else 0
            if marker == "1." and bullet is not None:
                number = number + 1 if number else int(bullet.get("startAt", 1))
                marker = f"{number}."
            else:
                number = 0
            indent = " " * sum(width for _, _, width in open_levels)
            open_levels.append((level, number, len(marker) + 1))
            continued = "\n" + indent + " " * (len(marker) + 1)
            items.append(f"{indent}{marker} {text.replace(chr(10), continued)}")
        end_list()
        return blocks

    def _paragraph(self, paragraph: Any, styles: list[Any], link: str, heading: bool = False) -> str:
        _, properties = _paragraph_level(paragraph, styles)
        defaults = [found for source in properties if (found := source.find(qn("a:defRPr"))) is not None]
        pieces: list[tuple[str, _StyledText]] = []
        for run in paragraph:
            if run.tag == qn("a:br"):
                pieces.append((link, _StyledText("\n")))
            elif run.tag in (qn("a:r"), qn("a:fld")):
                own = run.find(qn("a:rPr"))
                looks = ([] if own is None else [own]) + defaults
                bold, italic = (
                    _is_true(next((look.get(name) for look in looks if look.get(name)), None))
                    for name in ("b", "i")
                )
                url = "" if own is None else self._url(own.find(qn("a:hlinkClick")))
                # The Markdown heading already expresses the look of a title.
                piece = _StyledText(run.findtext(qn("a:t")) or "", bold and not heading, italic)
                pieces.append((url or link, piece))

        parts = []
        for url, group in groupby(pieces, key=lambda piece: piece[0]):
            linked = [piece for _, piece in group]
            if not url:
                parts.extend(linked)
                continue
            text = _render_styled_text(linked)
            label = text.strip()
            parts.append(_StyledText(text.replace(label, _markdown_link(label, url), 1) if label else text))
        return _render_styled_text(parts)

    def _url(self, element: Any, attribute: str = "r:id") -> str:
        """Return the address of a link; links to other slides have none."""
        relation = None if element is None else self.part.rels.get(element.get(qn(attribute)))
        if relation is None or not relation.is_external:
            return ""
        return str(relation.target_ref)


def _paragraph_level(paragraph: Any, styles: list[Any]) -> tuple[int, list[Any]]:
    """Return the level of a paragraph and all properties that apply to it, the nearest first."""
    own = paragraph.find(qn("a:pPr"))
    level = 0 if own is None else int(own.get("lvl", 0))
    inherited = [style.find(qn(f"a:lvl{level + 1}pPr")) for style in styles]
    return level, [source for source in (own, *inherited) if source is not None]


def _chart_values(source: Any) -> dict[int, str]:
    """Return the stored values of a chart's categories or numbers, by position."""
    if source is None:
        return {}
    levels = list(source.iter(qn("c:lvl")))
    if levels:  # such as months within years, the inner level first
        inner = _chart_points(levels[0], "General")
        for level in levels[1:]:
            outer, label = _chart_points(level, "General"), ""
            for position in sorted(inner):
                label = outer.get(position, label)
                inner[position] = f"{label} / {inner[position]}"
        return inner
    return _chart_points(source, next((str(code.text) for code in source.iter(qn("c:formatCode"))), ""))


def _chart_points(source: Any, code: str) -> dict[int, str]:
    points = {}
    for point in source.iter(qn("c:pt")):
        text = point.findtext(qn("c:v")) or ""
        point_code = point.get("formatCode") or code
        if point_code:  # only numbers have a format
            try:
                value: Any = float(text)
                if is_date_format(point_code):
                    value = from_excel(value)
                text = format_value(value, point_code)
            except (ValueError, OverflowError):
                pass
        points[int(point.get("idx", 0))] = _escape_markdown_cell(text)
    return points


def _chart_blocks(chart: Any) -> list[str]:
    """Render the numbers stored in a chart; series with the same categories share a table."""
    tables: list[tuple[dict[int, str], list[tuple[str, dict[int, str]]]]] = []
    for series in chart.iter(qn("c:ser")):
        name = series.find(qn("c:tx"))
        label = "" if name is None else " ".join(value.text or "" for value in name.iter(qn("c:v")))
        points = series.find(qn("c:xVal"))
        header = "X" if points is not None else ""
        categories = _chart_values(series.find(qn("c:cat")) if points is None else points)
        values = series.find(qn("c:val"))
        numbers = _chart_values(series.find(qn("c:yVal")) if values is None else values)
        if not numbers:
            continue
        columns = [(_escape_markdown_cell(label), numbers)]
        sizes = _chart_values(series.find(qn("c:bubbleSize")))
        if sizes:
            columns.append((_escape_markdown_cell(f"{label} (size)"), sizes))
        same = next((table for table in tables if table[0] == {-1: header, **categories}), None)
        if same:
            same[1].extend(columns)
        else:
            tables.append(({-1: header, **categories}, columns))

    title = chart.find(f"{qn('c:chart')}/{qn('c:title')}")
    text = "" if title is None else " ".join(
        "".join(item.text or "" for item in title.iter(qn("a:t"), qn("c:v"))).split()
    )
    blocks = [f"**{text}**"] if text and tables else []
    for categories, columns in tables:
        positions = sorted({position for _, numbers in columns for position in numbers} | categories.keys())
        rows = [[categories[-1], *(label for label, _ in columns)]]
        for position in positions[1:]:
            category = categories.get(position, "" if len(categories) > 1 else str(position + 1))
            rows.append([category, *(numbers.get(position, "") for _, numbers in columns)])
        blocks.append(_table_to_markdown(rows))
    return blocks


def _convert_with_python_pptx(
    source: Path, target_dir: Path, cfg: ConversionConfig, skipped: list[str]
) -> str | None:
    """Convert PPTX, one section for each slide."""
    try:
        presentation = Presentation(str(source))
        defaults = presentation.part._element.find(qn("p:defaultTextStyle"))
        images = _ImageFiles(source, target_dir, skipped)
        slides = list(presentation.slides)
        blocks: list[str] = []
        shown = 0
        for number, slide in enumerate(
            tqdm(
                slides,
                desc="  Processing slides",
                unit="slide",
                ncols=60,
                ascii=True,
                disable=not cfg.show_progress or len(slides) < 50,
            ),
            start=1,
        ):
            if slide._element.get("show") in ("0", "false"):
                skipped.append(f"Slide {number}: hidden")
                continue
            shown += 1
            reported = len(skipped)
            reader = _SlideReader(slide, number, defaults, images)
            content = reader.read()
            blocks.extend([f"<!-- Slide {number} -->", *content])
            skipped.extend(reader.report())
            if not content and len(skipped) == reported:
                skipped.append(f"Slide {number}: empty, or drawn without text and images")

        if images.count:
            logger.info("  Extracted %d image(s) to %s", images.count, images.folder)
        return _yaml_frontmatter(source, {"slides": shown}) + "\n\n".join(blocks)
    except Exception as e:
        logger.error("python-pptx conversion failed: %s", e)
        return None
