"""MIME encoding/decoding utilities for email processing."""

from __future__ import annotations

from email.header import decode_header
from typing import List, Dict, Optional


def decode_mime_header(value: Optional[str]) -> str:
    """Decodes MIME-encoded strings (e.g., email headers, attachment names).
    
    Args:
        value: The MIME-encoded string.
        
    Returns:
        The decoded string.
    """
    if not value:
        return ''
    decoded = decode_header(value)
    parts = []
    for content, encoding in decoded:
        if isinstance(content, bytes):
            try:
                parts.append(content.decode(encoding or 'utf-8', errors='ignore'))
            except LookupError:
                parts.append(content.decode('utf-8', errors='ignore'))
        else:
            parts.append(content)
    return ''.join(parts)


def parse_email_addresses(header_value: Optional[str], decode_names: bool = True) -> List[Dict[str, str]]:
    """Parses an email header string into a structured list of addresses.
    
    Args:
        header_value: The header value containing email addresses (e.g., "From", "To").
        decode_names: If True, decode MIME-encoded names.
        
    Returns:
        A list of dictionaries with 'name', 'email', and 'display' keys.
    """
    if not header_value:
        return []
    
    from email.utils import getaddresses
    
    addresses = getaddresses([header_value])
    result = []
    for name, email_address in addresses:
        # Decode MIME headers if requested
        decoded_name = decode_mime_header(name) if decode_names and name else (name.strip() if name else '')
        email_address = email_address.strip() if email_address else ''
        
        # Build display string
        display = email_address or ''
        if decoded_name and email_address:
            display = f"{decoded_name} <{email_address}>"
        elif decoded_name:
            display = decoded_name
        
        result.append({
            'name': decoded_name,
            'email': email_address,
            'display': display
        })
    return result


def sanitize_filename(text: str, fallback: str = "file", max_len: int = 100) -> str:
    """Sanitizes a string to be used as a filename.
    
    Removes or replaces characters that are invalid in filenames.
    Supports international characters.
    
    Args:
        text: The text to sanitize.
        fallback: Fallback string if text is empty after sanitization.
        max_len: Maximum length of the resulting filename.
        
    Returns:
        Sanitized filename string.
    """
    import unicodedata
    import re
    
    if not text:
        return fallback
    
    # Normalize Unicode
    text = unicodedata.normalize('NFKD', text)
    
    # Remove invalid filename characters
    # Windows: < > : " / \ | ? *
    # Unix: /
    invalid_chars = r'[<>:"/\\|?*\x00-\x1f]'
    text = re.sub(invalid_chars, '_', text)
    
    # Remove leading/trailing dots and spaces (Windows)
    text = text.strip('. ')
    
    # Truncate if too long
    if len(text) > max_len:
        text = text[:max_len]
    
    # If empty after sanitization, use fallback
    if not text:
        text = fallback
    
    return text

