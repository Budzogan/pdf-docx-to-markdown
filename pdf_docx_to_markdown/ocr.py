"""Read scanned pages with a local copy of pdf-image-ocr-to-markdown."""

from __future__ import annotations

import logging
import re
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

import pymupdf

logger = logging.getLogger(__name__)

_SCRIPT = "convert_to_markdown.py"


def _is_ocr_dir(folder: Path) -> bool:
    return (folder / _SCRIPT).is_file()


def _ocr_pages(
    source: Path, pages: list[int], ocr_dir: Path, show_progress: bool = True
) -> dict[int, str]:
    """Return the Markdown of each page that could be read, by page number."""
    # The OCR converter keeps its large dependencies in its own environment.
    environments = (ocr_dir / ".venv/Scripts/python.exe", ocr_dir / ".venv/bin/python")
    python = next((str(path) for path in environments if path.is_file()), sys.executable)

    logger.info("  Reading %d scanned page(s) with OCR...", len(pages))
    with TemporaryDirectory(prefix="ocr-") as temporary:
        # One file for each page keeps the page numbers; one run loads the models only once.
        inputs, outputs = Path(temporary, "pages"), Path(temporary, "markdown")
        inputs.mkdir()
        with pymupdf.open(str(source)) as document:
            for page in pages:
                with pymupdf.open() as single:
                    single.insert_pdf(document, from_page=page - 1, to_page=page - 1)
                    single.save(str(inputs / f"page_{page}.pdf"))
        try:
            subprocess.run(
                [python, str(ocr_dir / _SCRIPT), "--pdf-ocr", str(inputs), str(outputs)],
                stdin=subprocess.DEVNULL,
                capture_output=not show_progress,
                check=False,  # the pages that did work are used
            )
        except OSError as exc:
            logger.error("Could not start OCR: %s", exc)
        return {
            page: re.sub(r"<!--.*?-->", "", path.read_text(encoding="utf-8"), flags=re.DOTALL).strip()
            for page in pages
            if (path := outputs / f"page_{page}.md").is_file()
        }
