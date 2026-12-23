"""Convert one document of any supported type."""

from __future__ import annotations

import logging
import stat
import time
from datetime import datetime
from pathlib import Path

from .docx import _convert_with_python_docx
from .pdf import _convert_pdf
from .pptx import _convert_with_python_pptx
from .shared import _DEFAULT_CONFIG, SUPPORTED_EXTENSIONS, ConversionConfig
from .xlsx import _convert_with_openpyxl

logger = logging.getLogger(__name__)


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
    skipped: list[str] | None = None,
) -> str | None:
    """Write the document as Markdown and return the path, or None if that failed.

    Descriptions of content that could not be converted are added to *skipped*.
    """
    if skipped is None:
        skipped = []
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
        markdown_content = _convert_pdf(source, effective_output, cfg, skipped)
    elif source.suffix.lower() == ".xlsx":
        logger.info("  Processing XLSX...")
        markdown_content = _convert_with_openpyxl(source, effective_output, cfg, skipped)
    elif source.suffix.lower() == ".pptx":
        logger.info("  Processing PPTX...")
        markdown_content = _convert_with_python_pptx(source, effective_output, cfg, skipped)
    else:
        logger.info("  Processing DOCX...")
        markdown_content = _convert_with_python_docx(source, effective_output, cfg, skipped)

    elapsed = time.time() - t_start

    if markdown_content is None:
        logger.error("  ERROR: Failed to convert %s.", source.name)
        return None

    md_path = effective_output / f"{source.stem}.md"
    md_path.write_text(markdown_content, encoding="utf-8")

    out_size_kb = md_path.stat().st_size / 1024
    mins, secs = divmod(int(elapsed), 60)
    time_str = f"{mins}m {secs}s" if mins else f"{secs:.1f}s"

    for entry in skipped:
        logger.warning("  Skipped - %s", entry)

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
