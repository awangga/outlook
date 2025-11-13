"""Date and time utilities for email processing."""

from __future__ import annotations

from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from typing import Optional


def normalize_email_date(date_raw: Optional[str]) -> Optional[datetime]:
    """Normalizes a raw date string from email header into a timezone-aware datetime.
    
    Args:
        date_raw: The raw date string from the email header.
        
    Returns:
        A timezone-aware datetime object, or None if parsing fails.
    """
    if not date_raw:
        return None
    try:
        parsed = parsedate_to_datetime(date_raw)
        if parsed and parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        return parsed
    except Exception:
        return None


def format_email_date(date_obj: Optional[datetime], format_str: str = "%Y-%m-%d %H:%M:%S") -> str:
    """Format a datetime object for display.
    
    Args:
        date_obj: The datetime object to format.
        format_str: The format string (default: ISO-like format).
        
    Returns:
        Formatted date string, or empty string if date_obj is None.
    """
    if not date_obj:
        return ""
    return date_obj.strftime(format_str)

