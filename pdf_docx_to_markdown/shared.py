"""Settings and Markdown helpers used by all converters."""

from __future__ import annotations

import json
import re
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote

SUPPORTED_EXTENSIONS = {".docx", ".pdf", ".pptx", ".xlsx"}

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

_SKIP_CONTENT_TYPES = {
    "image/x-emf",
    "image/x-wmf",
    "image/emf",
    "image/wmf",
    "application/x-msmetafile",
}


@dataclass
class ConversionConfig:
    """Configurable thresholds and limits for document conversion."""

    heading1_threshold: int = 6
    heading2_threshold: int = 3
    heading3_threshold: int = 2
    font_sample_pages: int = 20
    output_dir: Path | None = None
    show_progress: bool = True
    ocr_dir: Path | None = None  # folder of pdf-image-ocr-to-markdown


_DEFAULT_CONFIG = ConversionConfig()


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


def _escape_markdown_cell(cell: str | None) -> str:
    """Normalize table cell content so it renders safely in Markdown tables."""
    if cell is None:
        return ""

    text = str(cell).replace("\r\n", "\n").replace("\r", "\n").strip()
    text = text.replace("\\", "\\\\")
    text = text.replace("\n", "<br>")
    text = text.replace("|", "\\|")
    return text


def _markdown_link(text: str, url: str) -> str:
    """Link text to an address, encoding what would end the link or a table cell early."""
    label = text.replace("[", "\\[").replace("]", "\\]")
    destination = re.sub(r"[\s()<>|\\]", lambda match: quote(match[0], safe=""), url.strip())
    return f"[{label}]({destination})"


def _image_extension(content_type: str) -> str | None:
    """Map an image content type to a file extension, or None to skip."""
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


class _ImageFiles:
    """Writes the images of a document next to its Markdown, each of them once."""

    def __init__(self, source: Path, target_dir: Path, skipped: list[str]) -> None:
        self.stem = source.stem
        self.folder = target_dir / f"{source.stem}_images"
        self.skipped = skipped
        self.names: dict[str, str | None] = {}  # part of the document -> filename

    def markdown(
        self, part: str, content_type: str, read: Callable[[], bytes], where: str, alt: str = ""
    ) -> str | None:
        """Return the Markdown of an image, or None if its type is not supported."""
        if part not in self.names:
            extension = _image_extension(content_type)
            if extension is None:
                name = part.rpartition("/")[2]
                self.skipped.append(f"{where}: image {name}, unsupported type {content_type}")
                self.names[part] = None
            else:
                filename = f"img_{self.count + 1}.{extension}"
                self.folder.mkdir(parents=True, exist_ok=True)
                (self.folder / filename).write_bytes(read())
                self.names[part] = filename
        saved = self.names[part]
        return _markdown_image(self.stem, saved, alt or saved) if saved else None

    @property
    def count(self) -> int:
        return sum(1 for name in self.names.values() if name)


def _plural(count: int, name: str) -> str:
    return f"{count} {name}{'s' if count > 1 else ''}"


@dataclass
class _StyledText:
    text: str
    bold: bool = False
    italic: bool = False


def _render_styled_text(pieces: list[_StyledText]) -> str:
    """Join pieces of text and mark the bold and italic ones."""
    # Office cuts text into arbitrary runs, so neighbours with the same style are joined first.
    merged: list[_StyledText] = []
    for piece in pieces:
        if not piece.text:
            continue
        previous = merged[-1] if merged else _StyledText("")
        same_style = (piece.bold, piece.italic) == (previous.bold, previous.italic)
        if merged and (same_style or not piece.text.strip()):
            previous.text += piece.text
        else:
            merged.append(_StyledText(piece.text, piece.bold, piece.italic))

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
