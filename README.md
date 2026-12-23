# pdf-docx-to-markdown

A local converter for turning text-based PDFs, Word documents, Excel workbooks and PowerPoint presentations into Markdown for notes, internal documentation and AI-assisted workflows. It was designed around a one-click Windows workflow, with a Python command-line interface for batch processing. Once dependencies are installed, document conversion runs offline.

The converter extracts headings, lists, tables and images where the source exposes them. It works best with digital documents. For scanned PDFs or standalone images, see the companion [OCR converter](https://github.com/Budzogan/pdf-image-ocr-to-markdown).

## Windows quick start

1. Drag PDF, DOCX, XLSX or PPTX files, or folders of them, onto [CONVERT_DOCS.bat](CONVERT_DOCS.bat). Or place the files next to it and double-click it.
2. The launcher looks for Python 3.10 or later, can attempt installation if needed, creates a local `.venv` and installs dependencies when they are missing or [pyproject.toml](pyproject.toml) has changed.
3. When conversion finishes, find the Markdown under `md_output\` next to the launcher. A dropped folder is converted with its subfolders and keeps its own folder there. If a file with `&` in its name cannot be dropped, drop its folder.

## Linux setup

With Python 3.10 or later:

```bash
git clone https://github.com/Budzogan/pdf-docx-to-markdown
cd pdf-docx-to-markdown
python3 -m venv .venv
.venv/bin/python -m pip install .

.venv/bin/pdf-docx-to-markdown -r "path/to/folder"
```

The Markdown goes to `md_output/` in the folder where you run the command. If creating `.venv` fails on Debian or Ubuntu, run `sudo apt install python3-venv` first. The virtual environment is needed because recent versions of these systems do not let pip install into the system Python.

## Command-line setup

From a clone, with Python 3.10 or later:

```bash
python -m pip install .
pdf-docx-to-markdown --version
```

From the clone, `python pdf_docx_to_markdown.py` takes the same arguments.

```bash
# Convert one or more documents or folders
pdf-docx-to-markdown "path/to/file.pdf"
pdf-docx-to-markdown "report.docx" "path/to/folder"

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
| `-r`, `--recursive` | Visit subdirectories and mirror their relative structure under the destination. A folder given by name gets its own folder there. |
| `-n`, `--dry-run` | Preview input and output paths. |
| `-y`, `--yes` | Run an interactive-shell batch without prompts. |
| `-v`, `--verbose` / `-q`, `--quiet` | Debug output or errors only. Quiet mode also skips prompts. |
| `--ocr-dir` | Read scanned pages with the OCR converter in this folder. |
| `--h1-threshold`, `--h2-threshold`, `--h3-threshold` | Tune PDF heading size gaps in points. |
| `--font-sample-pages` | Choose how many pages to sample for PDF body font size. |
| `--version` | Show the package version. |

Each successful conversion writes one UTF-8 Markdown file with source metadata. Keep any `<document>_images/` sibling folder next to the file. The same output path is replaced on rerun. In a batch, if two input documents would produce the same Markdown path, both conflicting inputs are skipped and the other files continue. Rename one input or run those files into separate destinations. Every run also writes `conversion_report.txt` to the output directory. It lists each document with what was left out, such as unsupported images, equations, charts, hidden sheets and slides, and scanned pages. Exit status `1` indicates a failed conversion or a batch collision.

## Extraction and limits

- **PDF:** pdfplumber extracts text and tables while PyMuPDF extracts images. Lines are joined into paragraphs, words hyphenated at a line end are mended, and headings are recognised by their font-size gap. Two-column pages are read one column after the other. Repeated headers, footers and page numbers are removed. Pages with more columns, equations or heavy formatting can produce imperfect reading order. Scanned pages have no text to extract, see [Scanned pages](#scanned-pages).
- **DOCX:** python-docx reads the document structure for paragraphs, headings, lists, bold and italic text, hyperlinks, Markdown-style tables and embedded images. Tracked changes are read as if accepted. Footnotes and endnotes become Markdown footnotes (`[^1]`), and text boxes follow the paragraph they are anchored to. Headers and footers are not extracted. Tiny PDF decorations and unsupported Word image types such as EMF/WMF are skipped.
- **XLSX:** openpyxl reads each visible sheet as a heading and Markdown tables. Empty rows divide tables, and empty rows and columns around the data are dropped. Numbers, percentages, currency and dates follow the cell format, always with English month names, a decimal point and thousands commas. Dates in the system date format of Excel are written as `2026-03-05`. The first cell of a merged range keeps its text, which is repeated on each row of a tall one. Hyperlinks and images are kept.
  - Formulas show the last calculated value. A file written by a program that does not calculate has no such values. The formula itself is then shown and the report says so. Open and save the file in Excel or LibreOffice to store the values.
  - Hidden sheets, rows and columns, charts, text boxes, cell comments and embedded objects are left out and reported. Colours, bold and italic text, links to other cells, headers and footers are not extracted. Password-protected files, and the older XLS format, cannot be read.
  - Rows are read one at a time, so memory use stays low. A sheet with a million cells takes well under a minute on a recent computer.
- **PPTX:** python-pptx reads each slide as a section with a slide number comment and its title as heading. Text boxes are read from top to bottom and left to right, and grouped shapes stay together. Bullet and numbered lists keep their levels. Bold and italic text, hyperlinks, tables, images with their descriptions and speaker notes are kept. The numbers stored in a chart become a table.
  - Hidden slides and objects, SmartArt, video, audio, equations, comments, embedded objects and background images are left out and reported. The newer chart types, such as waterfall and funnel, are reported too. A video keeps its still image.
  - Footers, slide numbers, shapes without text, and anything drawn on the slide master or layout are not extracted.
- Progress bars and timing are available in the terminal. Table formatting is reduced to what Markdown can represent.

### Scanned pages

Scanned PDF pages can be read with the companion [OCR converter](https://github.com/Budzogan/pdf-image-ocr-to-markdown). Place a copy next to this folder under the name `pdf-image-ocr-to-markdown` and run its launcher once, so that its dependencies are installed. `CONVERT_DOCS.bat` then uses it for scanned pages. On the command line, name the folder:

```bash
pdf-docx-to-markdown "scan.pdf" --ocr-dir "../pdf-image-ocr-to-markdown"
```

Only pages without a text layer go through OCR, which is much slower than normal conversion. The page image stays in the output above the recognised text, and the page comment says that OCR was used. Pages where OCR failed or found nothing are listed in the conversion report.

## Development

[pyproject.toml](pyproject.toml) defines packaging, the CLI and development dependencies. The [CI workflow](.github/workflows/ci.yml) runs on Windows and Ubuntu with Python 3.10 and 3.13.

```bash
python -m pip install -e ".[dev]"
python -m ruff check .
python -m pytest --tb=short -q
python -m mypy pdf_docx_to_markdown --ignore-missing-imports
```

For reports, include the command, tool and Python versions, and a synthetic or publicly shareable input. [Open an issue](https://github.com/Budzogan/pdf-docx-to-markdown/issues/new/choose).

## License

The repository is [MIT licensed](LICENSE). PyMuPDF has its own AGPL or commercial licensing terms. [PyMuPDF licensing](https://pymupdf.readthedocs.io/en/latest/about.html#license-and-copyright)
