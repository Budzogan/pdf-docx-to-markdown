"""Convert PDF, DOCX, XLSX and PPTX files to clean Markdown locally."""

from .convert import convert_document_to_markdown
from .shared import ConversionConfig

__version__ = "1.1.0"

__all__ = ["ConversionConfig", "__version__", "convert_document_to_markdown"]
