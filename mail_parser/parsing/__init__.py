"""Parsing and extraction modules for email content."""

from .html_extractor import HTMLExtractor, extract_text_from_html
from .attachment_parser import (
    parse_attachment_with_docling,
    extract_attachment_text,
    is_docling_supported,
)

__all__ = [
    'HTMLExtractor',
    'extract_text_from_html',
    'parse_attachment_with_docling',
    'extract_attachment_text',
    'is_docling_supported',
]

