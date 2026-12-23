"""Run the converter from a clone: python pdf_docx_to_markdown.py [options]"""

import sys

# The folder of the same name takes precedence over this file.
from pdf_docx_to_markdown.cli import main

if __name__ == "__main__":
    sys.exit(main())
