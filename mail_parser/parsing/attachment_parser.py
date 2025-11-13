"""Attachment parsing utilities using Docling for document extraction.

This module provides functionality to extract text content from email attachments
using Docling library. Supports PDF, DOCX, XLSX, PPTX, HTML, and image formats.
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Optional, Dict, Any
import logging

logger = logging.getLogger(__name__)

# Supported attachment types for Docling parsing
DOCLING_SUPPORTED_TYPES = {
    'application/pdf',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',  # DOCX
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',  # XLSX
    'application/vnd.openxmlformats-officedocument.presentationml.presentation',  # PPTX
    'application/msword',  # DOC
    'application/vnd.ms-excel',  # XLS
    'application/vnd.ms-powerpoint',  # PPT
    'text/html',
    'image/png',
    'image/jpeg',
    'image/tiff',
}


def is_docling_supported(content_type: str) -> bool:
    """Check if content type is supported by Docling.
    
    Args:
        content_type: MIME content type (e.g., 'application/pdf')
        
    Returns:
        True if Docling can parse this content type
    """
    return content_type.lower() in DOCLING_SUPPORTED_TYPES


def parse_attachment_with_docling(
    attachment_data: bytes,
    filename: str,
    content_type: str,
    max_text_length: Optional[int] = None
) -> Dict[str, Any]:
    """Extract text content from attachment using Docling.
    
    Args:
        attachment_data: Raw bytes of the attachment
        filename: Original filename
        content_type: MIME content type
        max_text_length: Maximum length of extracted text (None for no limit)
        
    Returns:
        Dictionary with:
            - success: bool - whether extraction succeeded
            - text: str - extracted text content
            - error: Optional[str] - error message if failed
            - metadata: Dict - additional metadata (pages, tables, etc.)
    """
    if not is_docling_supported(content_type):
        return {
            'success': False,
            'text': '',
            'error': f'Content type {content_type} not supported by Docling',
            'metadata': {}
        }
    
    try:
        from docling.document_converter import DocumentConverter
        
        # Create converter
        converter = DocumentConverter()
        
        # Convert attachment bytes to file-like object
        file_obj = io.BytesIO(attachment_data)
        
        # Convert document
        result = converter.convert(file_obj)
        
        # Extract text from document
        text = result.document.export_to_markdown()
        
        # Limit text length if requested
        if max_text_length and len(text) > max_text_length:
            text = text[:max_text_length] + "\n\n... (текст обрезан)"
        
        # Extract metadata
        metadata = {
            'pages': len(result.document.pages) if hasattr(result.document, 'pages') else 0,
            'has_tables': any(
                hasattr(item, 'export_to_dataframe') 
                for item in result.document.iterate_items()
            ) if hasattr(result.document, 'iterate_items') else False,
        }
        
        return {
            'success': True,
            'text': text,
            'error': None,
            'metadata': metadata
        }
        
    except ImportError:
        error_msg = "Docling not installed. Install with: pip install 'outlook-parser[docling]'"
        logger.warning(error_msg)
        return {
            'success': False,
            'text': '',
            'error': error_msg,
            'metadata': {}
        }
    except Exception as e:
        error_msg = f"Failed to parse attachment with Docling: {e}"
        logger.error(error_msg)
        return {
            'success': False,
            'text': '',
            'error': error_msg,
            'metadata': {}
        }


def extract_attachment_text(
    attachment_data: bytes,
    filename: str,
    content_type: str,
    use_docling: bool = True,
    max_text_length: Optional[int] = 10000
) -> Optional[str]:
    """Extract text content from attachment.
    
    Convenience function that uses Docling if available and supported.
    
    Args:
        attachment_data: Raw bytes of the attachment
        filename: Original filename
        content_type: MIME content type
        use_docling: Whether to use Docling for parsing
        max_text_length: Maximum length of extracted text
        
    Returns:
        Extracted text content, or None if extraction failed
    """
    if not use_docling:
        return None
    
    result = parse_attachment_with_docling(
        attachment_data=attachment_data,
        filename=filename,
        content_type=content_type,
        max_text_length=max_text_length
    )
    
    if result['success']:
        return result['text']
    
    return None

