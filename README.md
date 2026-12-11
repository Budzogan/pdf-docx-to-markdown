# pdf-docx-to-markdown

A local converter for turning text-based PDFs and Word documents into Markdown for notes, internal documentation and AI-assisted workflows. It was designed around a one-click Windows workflow, with a Python command-line interface for batch processing. Once dependencies are installed, document conversion runs offline.

The converter extracts headings, lists, tables and images where the source exposes them. It works best with digital documents. For scanned PDFs or standalone images, see the companion [OCR converter](https://github.com/Budzogan/pdf-image-ocr-to-markdown).

## Windows quick start

1. Place PDF or DOCX files next to [CONVERT_DOCS.bat](CONVERT_DOCS.bat).
2. Double-click the launcher. It looks for Python 3.10 or later, can attempt installation if needed, creates a local `.venv` and installs dependencies as needed.
3. When conversion finishes, find the Markdown under `md_output\`. The launcher passes `-y` so it can process the whole folder.

## Command-line setup

From a clone, with Python 3.10 or later:

```bash
python -m pip install .
pdf-docx-to-markdown --version
```

To use the script entry point, install [requirements_extract.txt](requirements_extract.txt) with `python -m pip install -r requirements_extract.txt`, then run `python pdf_docx_to_markdown.py` with the same arguments.

```bash
# Convert one document
pdf-docx-to-markdown "path/to/file.pdf"

# Convert all supported files in the working directory without prompts
pdf-docx-to-markdown -y

# Preview a recursive conversion and its destination paths
pdf-docx-to-markdown -r -n -o "path/to/output"

# Run the recursive conversion
pdf-docx-to-markdown -r -y -o "path/to/output"
```

| Option | Behavior |
| --- | --- |
| `-o`, `--output-dir` | Set the output directory. Default is `md_output/` under the working directory. |
| `-r`, `--recursive` | Visit subdirectories and mirror their relative structure under the destination. |
| `-n`, `--dry-run` | Preview input and output paths. |
| `-y`, `--yes` | Run an interactive-shell batch without prompts. |
| `-v`, `--verbose` / `-q`, `--quiet` | Debug output or errors only. Quiet mode also skips prompts. |
| `--h1-threshold`, `--h2-threshold`, `--h3-threshold` | Tune PDF heading size gaps in points. |
| `--font-sample-pages` | Choose how many pages to sample for PDF body font size. |
| `--version` | Show the package version. |

Each successful conversion writes one UTF-8 Markdown file with source metadata. Keep any `<document>_images/` sibling folder next to the file. The same output path is replaced on rerun. In a batch, if two input documents would produce the same Markdown path, both conflicting inputs are skipped and the other files continue. Rename one input or run those files into separate destinations. Exit status `1` indicates a failed conversion or a batch collision.

## Extraction and limits

- **PDF:** pdfplumber extracts text and tables while PyMuPDF extracts images. Blocks are ordered by page position and headings by their font-size gap. Multi-column, equation-heavy and highly formatted pages can produce imperfect reading order. Scans without a usable text layer need OCR.
- **DOCX:** python-docx reads the document structure for paragraphs, headings, lists, hyperlinks, Markdown-style tables and embedded images. Tiny PDF decorations and unsupported Word image types such as EMF/WMF are skipped.
- Progress bars and timing are available in the terminal. Table formatting is reduced to what Markdown can represent.

## Development

[pyproject.toml](pyproject.toml) defines packaging, the CLI and development dependencies. The [CI workflow](.github/workflows/ci.yml) runs on Windows and Ubuntu with Python 3.10 and 3.13.

```bash
python -m pip install -e ".[dev]"
python -m ruff check pdf_docx_to_markdown.py tests
python -m pytest --tb=short -q
python -m mypy pdf_docx_to_markdown.py --ignore-missing-imports
```

For reports, include the command, tool and Python versions, and a synthetic or publicly shareable input. [Open an issue](https://github.com/Budzogan/pdf-docx-to-markdown/issues/new/choose).

## Handover for the next AI

- Start at [pdf_docx_to_markdown.py](pdf_docx_to_markdown.py). `convert_document_to_markdown` is the callable entry point. `main` and `_run_cli` handle arguments and path mapping. The Windows launcher, installed command and direct script use the same converter.
- Preserve unattended batch behavior, UTF-8 source metadata and relative image links. Check directory recursion, destination collisions, individual failures and dry-run behavior in [test_cli.py](tests/test_cli.py).
- For extraction regressions, use the generated fixtures in [test_conversion.py](tests/test_conversion.py) and the edge cases in [test_helpers.py](tests/test_helpers.py). Include a small public or synthetic reproduction for any layout fix. The last functional update on `main` before this handover was [4d28937](https://github.com/Budzogan/pdf-docx-to-markdown/commit/4d28937b).
- Keep this package lightweight and offline at conversion time. OCR and its model setup belong in the companion project. Treat the Windows launcher and the requirements file as supported entry points when updating dependencies.

## License

The repository is [MIT licensed](LICENSE). PyMuPDF has its own AGPL or commercial licensing terms. [PyMuPDF licensing](https://pymupdf.readthedocs.io/en/latest/about.html#license-and-copyright)
