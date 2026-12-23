"""Settings and Markdown helpers used by all converters."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote

SUPPORTED_EXTENSIONS = {".docx", ".pdf", ".xlsx"}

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
