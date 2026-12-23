"""Convert Excel workbooks with openpyxl."""

from __future__ import annotations

import logging
import posixpath
import re
import warnings
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, NamedTuple
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from tqdm import tqdm

from .number_format import format_value
from .shared import (
    ConversionConfig,
    _escape_markdown_cell,
    _image_extension,
    _markdown_image,
    _markdown_link,
    _yaml_frontmatter,
)

logger = logging.getLogger(__name__)

_REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_ESCAPED_CHARACTER = re.compile(r"_x([0-9A-Fa-f]{4})_")
_HYPERLINK_FORMULA = re.compile(r'\s*HYPERLINK\(\s*"((?:[^"]|"")+)"\s*[,)]', re.IGNORECASE)
_CELL_SEPARATOR = "\x1f"  # not allowed in the XML of a workbook, so never part of a cell


class _Relation(NamedTuple):
    kind: str  # last part of the relationship type, such as "drawing"
    target: str
    external: bool


class _Range(NamedTuple):
    first_column: int
    first_row: int
    last_column: int
    last_row: int


@dataclass
class _SheetLayout:
    """What a sheet's XML says about its cells, apart from their values."""

    last_row: int = 0
    hidden_rows: set[int] = field(default_factory=set)
    hidden_columns: set[int] = field(default_factory=set)
    merged: list[_Range] = field(default_factory=list)
    links: dict[tuple[int, int], str] = field(default_factory=dict)
    link_areas: list[tuple[_Range, str]] = field(default_factory=list)
    unsaved: set[tuple[int, int]] = field(default_factory=set)  # formulas without a value
    cell_pictures: int = 0
    embedded_objects: int = 0


@dataclass
class _Drawings:
    images: list[tuple[int, str]] = field(default_factory=list)  # row and Markdown, sorted
    left_out: dict[str, int] = field(default_factory=dict)


def _name(element: Any) -> str:
    """Return the tag of an XML element without its namespace."""
    return str(element.tag).rpartition("}")[2]


def _is_true(value: str | None) -> bool:
    return value in ("1", "true")


def _plural(count: int, name: str) -> str:
    return f"{count} {name}{'s' if count > 1 else ''}"


def _relations(archive: ZipFile, part: str) -> dict[str, _Relation]:
    """Return what a part of the workbook file refers to, by relationship id."""
    folder, name = posixpath.split(part)
    path = posixpath.join(folder, "_rels", f"{name}.rels")
    if path not in archive.namelist():
        return {}
    relations = {}
    for element in ElementTree.fromstring(archive.read(path)):
        target = element.get("Target", "")
        external = element.get("TargetMode") == "External"
        if not external:
            target = posixpath.normpath(posixpath.join("/", folder, target)).lstrip("/")
        kind = element.get("Type", "").rpartition("/")[2]
        relations[element.get("Id", "")] = _Relation(kind, target, external)
    return relations


def _sheet_parts(archive: ZipFile) -> list[tuple[str, str, _Relation]]:
    """Return the name, state and file of each sheet, in the order of the tabs."""
    book = next(
        relation.target for relation in _relations(archive, "").values()
        if relation.kind == "officeDocument"
    )
    root = ElementTree.fromstring(archive.read(book))
    if "purl.oclc.org" in root.tag:
        raise ValueError("saved as Strict Open XML, save it as a normal Excel workbook first")
    relations = _relations(archive, book)
    return [
        (sheet.get("name", ""), sheet.get("state", "visible"), relations[sheet.get(f"{_REL_ID}id", "")])
        for sheet in root.iter()
        if _name(sheet) == "sheet"
    ]


def _read_layout(archive: ZipFile, part: str) -> _SheetLayout:
    """Read merged cells, links and hidden parts, which openpyxl leaves out for large files."""
    layout = _SheetLayout()
    relations = _relations(archive, part)
    row = 0
    with archive.open(part) as stream:
        for _, element in ElementTree.iterparse(stream):
            name = _name(element)
            if name == "row":
                row = layout.last_row = int(element.get("r", row + 1))
                if _is_true(element.get("hidden")):
                    layout.hidden_rows.add(row)
                column = 0
                for cell in element:
                    reference = cell.get("r")
                    if reference:
                        column = column_index_from_string(reference.rstrip("0123456789"))
                    else:
                        column += 1
                    _read_cell(cell, (row, column), layout)
                element.clear()
            elif name == "col" and _is_true(element.get("hidden")):
                first, last = int(element.get("min", 0)), int(element.get("max", 0))
                layout.hidden_columns.update(range(first, last + 1))
            elif name == "mergeCell":
                layout.merged.append(_Range(*range_boundaries(element.get("ref"))))
            elif name == "hyperlink":
                _read_hyperlink(element, relations, layout)
            elif name == "oleObjects":
                objects = {item.get("shapeId") for item in element.iter() if _name(item) == "oleObject"}
                layout.embedded_objects += len(objects)
    layout.merged.sort(key=lambda area: area.first_row)
    return layout


def _read_cell(element: Any, position: tuple[int, int], layout: _SheetLayout) -> None:
    formula = value = None
    for child in element:
        name = _name(child)
        if name == "f":
            formula = child
        elif name == "v":
            value = child.text
    if element.get("vm") and element.get("t") == "e" and value == "#VALUE!":
        layout.cell_pictures += 1
    if formula is None:
        return
    # Programs that calculate mark an empty result as text; others leave the value out.
    if not value and element.get("t") != "str":
        layout.unsaved.add(position)
    link = _HYPERLINK_FORMULA.match(formula.text or "")
    if link:
        layout.links[position] = link[1].replace('""', '"')


def _read_hyperlink(element: Any, relations: dict[str, _Relation], layout: _SheetLayout) -> None:
    relation = relations.get(element.get(f"{_REL_ID}id", ""))
    if relation is None or not relation.external:
        return  # a link to another place in the workbook
    url = relation.target
    if element.get("location"):
        url += f"#{element.get('location')}"
    area = _Range(*range_boundaries(element.get("ref")))
    if area[:2] == area[2:]:
        layout.links[area.first_row, area.first_column] = url
    else:
        layout.link_areas.append((area, url))


def _drawing_items(element: Any) -> Iterator[Any]:
    """Yield the pictures, charts and shapes of a drawing, reading only one version of each."""
    for child in element:
        name = _name(child)
        if name in ("pic", "graphicFrame", "sp"):
            yield child
        elif name != "Fallback":
            yield from _drawing_items(child)


class _ImageFiles:
    """Writes the images of a workbook, each of them once."""

    def __init__(self, archive: ZipFile, source: Path, target_dir: Path, skipped: list[str]) -> None:
        self.archive = archive
        self.stem = source.stem
        self.folder = target_dir / f"{source.stem}_images"
        self.skipped = skipped
        self.names: dict[str, str | None] = {}

    def markdown(self, relation: _Relation | None) -> str | None:
        """Return the Markdown of an image, or None if it had to be left out."""
        if relation is None:
            return None
        part = relation.target
        if part not in self.names:
            self.names[part] = self._save(relation)
        filename = self.names[part]
        return _markdown_image(self.stem, filename, filename) if filename else None

    def _save(self, relation: _Relation) -> str | None:
        part = relation.target
        if relation.external:
            self.skipped.append(f"Image {part}: linked, not stored in the workbook")
            return None
        name = posixpath.basename(part)
        suffix = name.rpartition(".")[2].lower()
        extension = "svg" if suffix == "svg" else _image_extension(f"image/{suffix}")
        if extension is None:
            self.skipped.append(f"Image {name}: unsupported type")
            return None
        if part not in self.archive.namelist():
            self.skipped.append(f"Image {name}: missing from the workbook")
            return None
        filename = f"img_{self.count + 1}.{extension}"
        self.folder.mkdir(parents=True, exist_ok=True)
        (self.folder / filename).write_bytes(self.archive.read(part))
        return filename

    @property
    def count(self) -> int:
        return sum(1 for name in self.names.values() if name)


def _read_drawings(archive: ZipFile, part: str, images: _ImageFiles) -> _Drawings:
    """Save the images placed on a sheet and count what else is drawn or attached there."""
    drawings = _Drawings()
    placed: list[tuple[int, int, str]] = []

    def leave_out(name: str, count: int = 1) -> None:
        drawings.left_out[name] = drawings.left_out.get(name, 0) + count

    for relation in _relations(archive, part).values():
        if relation.external or relation.kind not in ("drawing", "comments"):
            continue
        root = ElementTree.fromstring(archive.read(relation.target))
        if relation.kind == "comments":
            leave_out("cell comment", sum(1 for item in root.iter() if _name(item) == "comment"))
            continue
        relations = _relations(archive, relation.target)
        for anchor in root:
            start: Any = next((child for child in anchor if _name(child) == "from"), ())
            place = {_name(child): int(child.text or 0) for child in start if _name(child) in ("row", "col")}
            for item in _drawing_items(anchor):
                kind = _name(item)
                if kind == "pic":
                    blip = next((child for child in item.iter() if _name(child) == "blip"), None)
                    reference = "" if blip is None else (
                        blip.get(f"{_REL_ID}embed") or blip.get(f"{_REL_ID}link") or ""
                    )
                    markdown = images.markdown(relations.get(reference))
                    if markdown:
                        placed.append((place.get("row", 0) + 1, place.get("col", 0), markdown))
                elif kind == "sp":
                    has_text = any(_name(child) == "t" and child.text for child in item.iter())
                    leave_out("text box" if has_text else "drawn shape")
                elif any(_name(child) == "relIds" for child in item.iter()):
                    leave_out("SmartArt diagram")
                else:
                    leave_out("chart")
    drawings.images = [(row, markdown) for row, _, markdown in sorted(placed)]
    return drawings


def _clean_text(text: str) -> str:
    """Decode characters that Excel writes as _x000D_ and drop invisible control characters."""
    text = _ESCAPED_CHARACTER.sub(lambda match: chr(int(match[1], 16)), text)
    return re.sub(r"[\x00-\x08\x0b-\x1f\ud800-\udfff]", "", text)


class _SheetReader:
    """Turns the rows of one sheet into Markdown blocks."""

    def __init__(self, layout: _SheetLayout, drawings: _Drawings) -> None:
        self.layout = layout
        self.images = list(drawings.images)
        self.blocks: list[str] = []
        self.hidden_rows = 0
        self.hidden_columns: set[int] = set()
        # Each table row is kept as one string, which takes far less memory than its cells.
        self.table: list[str] = []
        self.table_start = 0
        self.used_columns: set[int] = set()

    def read(self, rows: Iterable[tuple[Any, ...]], formulas: Iterator[tuple[Any, ...]] | None) -> None:
        waiting = iter(self.layout.merged)
        next_merged = next(waiting, None)
        merged: list[tuple[int, int, str]] = []  # last row, column to show it in, text
        for number, row in enumerate(rows, start=1):
            texts = self._texts(number, row, next(formulas, ()) if formulas else ())
            while next_merged and next_merged.first_row <= number:
                column = next(
                    (
                        column for column in range(next_merged.first_column, next_merged.last_column + 1)
                        if column not in self.layout.hidden_columns
                    ),
                    None,
                )
                text = texts.get(next_merged.first_column)
                if column and text:
                    texts[column] = text
                    merged.append((next_merged.last_row, column, text))
                next_merged = next(waiting, None)
            if merged:
                merged = [area for area in merged if area[0] >= number]

            if number in self.layout.hidden_rows:
                self.hidden_rows += bool(texts)
                continue
            if self.layout.hidden_columns:
                hidden = texts.keys() & self.layout.hidden_columns
                self.hidden_columns |= hidden
                for column in hidden:
                    del texts[column]
            if texts:
                for _, column, text in merged:
                    texts.setdefault(column, text)
                self._add_row(number, texts)
            elif not merged:  # a row inside a merged cell does not divide a table
                self._end_table()
        self._end_table()
        self.blocks.extend(markdown for _, markdown in self.images)

    def _texts(self, number: int, row: tuple[Any, ...], formulas: tuple[Any, ...]) -> dict[int, str]:
        """Return the text of the cells that are not empty, by column."""
        layout = self.layout
        texts = {}
        for column, cell in enumerate(row, start=1):
            value = cell.value
            if value is None:
                if (number, column) not in layout.unsaved or column > len(formulas):
                    continue
                formula = formulas[column - 1].value
                formula = _clean_text(str(getattr(formula, "text", formula)))
                text = _escape_markdown_cell(f"`{formula}`")
            else:
                if isinstance(value, str):
                    value = _clean_text(value)
                text = _escape_markdown_cell(format_value(value, cell.number_format))
            if not text:
                continue
            url = layout.links.get((number, column))
            for area, target in layout.link_areas if url is None else ():
                if (
                    area.first_row <= number <= area.last_row
                    and area.first_column <= column <= area.last_column
                ):
                    url = target
            texts[column] = _markdown_link(text, url) if url else text
        return texts

    def _add_row(self, number: int, texts: dict[int, str]) -> None:
        if not self.table:
            self.table_start = number
        self.used_columns.update(texts)
        self.table.append(
            _CELL_SEPARATOR.join(texts.get(column, "") for column in range(1, max(texts) + 1))
        )

    def _end_table(self) -> None:
        if not self.table:
            return
        while self.images and self.images[0][0] < self.table_start:
            self.blocks.append(self.images.pop(0)[1])

        used = sorted(self.used_columns)
        lines = self.table
        if len(lines) == len(used) == 1:  # a title or a remark on its own
            self.blocks.append(lines[0].split(_CELL_SEPARATOR)[-1])
        else:
            columns: list[int] = []
            for column in used:
                between = range(columns[-1] + 1, column) if columns else range(0)
                # One empty column stands for any number of them.
                columns.extend([other for other in between if other not in self.layout.hidden_columns][:1])
                columns.append(column)
            for index, line in enumerate(lines):
                cells = line.split(_CELL_SEPARATOR)
                lines[index] = (
                    "| "
                    + " | ".join(cells[column - 1] if column <= len(cells) else "" for column in columns)
                    + " |"
                )
            lines.insert(1, "| " + " | ".join(["---"] * len(columns)) + " |")
            self.blocks.append("\n".join(lines))
        self.table = []
        self.used_columns = set()


def _column_names(columns: Iterable[int]) -> str:
    """Name columns the way Excel does, joining neighbours, such as "B, D-F"."""
    ranges: list[list[int]] = []
    for column in sorted(columns):
        if ranges and column == ranges[-1][1] + 1:
            ranges[-1][1] = column
        else:
            ranges.append([column, column])
    return ", ".join(
        get_column_letter(first) + (f"-{get_column_letter(last)}" if last > first else "")
        for first, last in ranges
    )


def _sheet_rows(workbook: Any, name: str, last_row: int) -> Iterator[tuple[Any, ...]]:
    sheet = workbook[name]
    # The recorded size can be wrong, or cover the whole sheet when only one cell is used.
    sheet.reset_dimensions()
    if last_row:
        for number, row in enumerate(sheet.iter_rows(), start=1):
            yield row
            if number >= last_row:
                return


def _convert_with_openpyxl(
    source: Path, target_dir: Path, cfg: ConversionConfig, skipped: list[str]
) -> str | None:
    """Convert XLSX row by row, so that large sheets need little memory."""
    workbook = formula_workbook = None
    try:
        # openpyxl warns about features that only matter when a workbook is saved again.
        with warnings.catch_warnings(), ZipFile(source) as archive:
            warnings.simplefilter("ignore")
            sheets = _sheet_parts(archive)
            workbook = load_workbook(source, read_only=True, data_only=True, keep_links=False)
            images = _ImageFiles(archive, source, target_dir, skipped)
            blocks: list[str] = []
            visible = 0

            for name, state, relation in sheets:
                label = f'Sheet "{name}"'
                if state != "visible":
                    skipped.append(f"{label}: hidden")
                    continue
                if relation.kind != "worksheet":
                    skipped.append(f"{label}: a {relation.kind}, not supported")
                    continue
                visible += 1
                layout = _read_layout(archive, relation.target)
                drawings = _read_drawings(archive, relation.target, images)
                rows = tqdm(
                    _sheet_rows(workbook, name, layout.last_row),
                    desc="  Processing rows",
                    total=layout.last_row,
                    unit="row",
                    ncols=60,
                    ascii=True,
                    disable=not cfg.show_progress or layout.last_row < 5000,
                )
                formulas = None
                if layout.unsaved:
                    if formula_workbook is None:
                        formula_workbook = load_workbook(source, read_only=True, keep_links=False)
                    formulas = _sheet_rows(formula_workbook, name, layout.last_row)
                reader = _SheetReader(layout, drawings)
                reader.read(rows, formulas)
                blocks.append(f"## {name}")
                blocks.extend(reader.blocks)
                _report_sheet(label, layout, drawings, reader, skipped)

        if images.count:
            logger.info("  Extracted %d image(s) to %s", images.count, images.folder)
        return _yaml_frontmatter(source, {"sheets": visible}) + "\n\n".join(blocks)
    except Exception as e:
        logger.error("openpyxl conversion failed: %s", e)
        return None
    finally:
        for opened in (workbook, formula_workbook):
            if opened is not None:
                opened.close()


def _report_sheet(
    label: str, layout: _SheetLayout, drawings: _Drawings, reader: _SheetReader, skipped: list[str]
) -> None:
    """Describe what is missing from the output of a sheet."""
    if layout.unsaved:
        cells = [f"{get_column_letter(column)}{row}" for row, column in sorted(layout.unsaved)[:5]]
        more = ", ..." if len(layout.unsaved) > len(cells) else ""
        skipped.append(
            f"{label}: {_plural(len(layout.unsaved), 'formula')} without a saved value "
            f"({', '.join(cells)}{more}), the formula is shown instead. "
            "Save the file in Excel or LibreOffice to store the values"
        )
    if reader.hidden_rows:
        skipped.append(f"{label}: {_plural(reader.hidden_rows, 'hidden row')}")
    if reader.hidden_columns:
        plural = "s" if len(reader.hidden_columns) > 1 else ""
        skipped.append(f"{label}: hidden column{plural} {_column_names(reader.hidden_columns)}")
    left_out = dict(drawings.left_out)
    left_out["picture inside a cell"] = layout.cell_pictures
    left_out["embedded object"] = layout.embedded_objects
    for name, count in left_out.items():
        if count == 1:
            skipped.append(f"{label}: 1 {name}, not supported")
        elif count:
            plural_name = "pictures inside cells" if name == "picture inside a cell" else f"{name}s"
            skipped.append(f"{label}: {count} {plural_name}, not supported")
    if not reader.blocks and not reader.hidden_rows and not reader.hidden_columns:
        skipped.append(f"{label}: empty")
