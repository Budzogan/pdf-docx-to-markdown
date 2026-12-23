"""Settings and Markdown helpers used by both converters."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote

SUPPORTED_EXTENSIONS = {".docx", ".pdf"}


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
