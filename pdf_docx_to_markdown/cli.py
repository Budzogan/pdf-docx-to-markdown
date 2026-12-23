"""Command-line interface and batch processing."""

from __future__ import annotations

import argparse
import logging
import os
import sys
import time
from collections import Counter
from datetime import datetime
from pathlib import Path

from . import __version__
from .convert import (
    _default_output_dir,
    _source_size,
    _supported_file_type,
    convert_document_to_markdown,
)
from .ocr import _is_ocr_dir
from .shared import SUPPORTED_EXTENSIONS, ConversionConfig

logger = logging.getLogger(__name__)

REPORT_NAME = "conversion_report.txt"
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


def _write_report(output_dir: Path, results: list[tuple[Path, str, list[str]]]) -> None:
    """Write what happened to each document of a run, and what was left out of it."""
    lines = [f"Conversion report, {datetime.now().strftime('%Y-%m-%d %H:%M')}"]
    for source, outcome, skipped in results:
        lines.extend(["", f"{source}: {outcome}"])
        lines.extend(f"  - {entry}" for entry in skipped)
    report = output_dir / REPORT_NAME
    if not output_dir.is_dir():  # nothing got as far as writing output
        return
    try:
        report.write_text("\n".join(lines) + "\n", encoding="utf-8", errors="replace")
    except OSError as exc:
        logger.error("Could not write %s: %s", report, exc)
    else:
        logger.info("  Report  : %s", report)


def _process_cli_file(
    source: Path,
    target: Path,
    cfg: ConversionConfig,
    dry_run: bool,
    skipped: list[str] | None = None,
) -> bool:
    try:
        if not dry_run:
            return convert_document_to_markdown(source, target, cfg, skipped) is not None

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
        description="Convert PDF, DOCX, XLSX and PPTX files to clean Markdown.",
    )
    parser.add_argument(
        "paths",
        nargs="*",
        metavar="path",
        help="PDF, DOCX, XLSX or PPTX files, or folders of them, to convert. The output of a folder goes "
        "to a folder of the same name. If omitted, all supported files in the current "
        "directory are converted.",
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
        help="Also convert subdirectories and preserve their paths in the output.",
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
        "--ocr-dir",
        type=Path,
        default=None,
        metavar="FOLDER",
        help="Folder of a pdf-image-ocr-to-markdown copy, used to read scanned pages.",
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
    ocr_dir = args.ocr_dir.expanduser().absolute() if args.ocr_dir else None
    if ocr_dir and not _is_ocr_dir(ocr_dir):
        parser.error(f"--ocr-dir: no pdf-image-ocr-to-markdown copy in {ocr_dir}")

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
        ocr_dir=ocr_dir,
    )

    try:
        return _run_cli(args, cfg)
    except KeyboardInterrupt:
        logger.error("Stopped by user.")
        return 130
    except OSError as exc:
        logger.error("Conversion failed: %s", exc)
        return 1


def _display_path(path: Path) -> str:
    """Return the path relative to the working directory if it lies inside it."""
    return str(path.relative_to(Path.cwd()) if path.is_relative_to(Path.cwd()) else path)


def _run_cli(args: argparse.Namespace, cfg: ConversionConfig) -> int:
    output_dir = Path(args.output_dir).expanduser().resolve() if args.output_dir else _default_output_dir()
    batch_start = time.time()
    batch_root = Path.cwd()

    jobs: list[tuple[Path, Path]] = []
    folders = [(batch_root, output_dir)] if not args.paths else []
    for argument in args.paths:
        path = Path(os.path.abspath(Path(argument).expanduser()))
        if path.is_dir():
            folders.append((path, output_dir / path.name))
        else:
            jobs.append((path, output_dir))
    for folder, target in folders:
        files = _collect_files(folder, recursive=args.recursive, output_dir=output_dir)
        if not files:
            logger.info("No %s files found in %s", " or ".join(sorted(SUPPORTED_EXTENSIONS)), folder)
        jobs.extend((source, target / source.parent.relative_to(folder)) for source in files)
    jobs = list(dict.fromkeys(jobs))
    if not jobs:
        return 0

    collisions = _batch_collisions(jobs)
    for source, target in jobs:
        if source in collisions:
            logger.error(
                "Output path conflict for %s (destination %s). Rename the source or convert it separately with -o.",
                _display_path(source),
                target / f"{source.stem}.md",
            )
    jobs = [(source, target) for source, target in jobs if source not in collisions]

    logger.info("\nFound %d file(s) to convert.", len(jobs))
    ok, failed = 0, len(collisions)
    results: list[tuple[Path, str, list[str]]] = [
        (source, "NOT CONVERTED, output path conflict", []) for source in sorted(collisions)
    ]
    prompt = not (args.quiet or args.dry_run) and _should_prompt_between_files(args.yes)

    for i, (source, target) in enumerate(jobs):
        skipped: list[str] = []
        done = _process_cli_file(source, target, cfg, args.dry_run, skipped)
        results.append((source, "converted" if done else "FAILED", skipped))
        if done:
            ok += 1
        else:
            failed += 1

        if i < len(jobs) - 1 and prompt:
            remaining = len(jobs) - i - 1
            if not _prompt_continue(_display_path(jobs[i + 1][0]), remaining):
                print("\n  Stopped by user.")
                results.extend((later, "NOT CONVERTED, stopped by user", []) for later, _ in jobs[i + 1 :])
                break

    if args.dry_run:
        logger.info("\n[dry-run] %d ready, %d failed", ok, failed)
        return 1 if failed else 0

    _write_report(output_dir, results)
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
