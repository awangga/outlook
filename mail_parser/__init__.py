"""Mail parser package: provides Outlook client + collector/sender utilities.

This package is organized into submodules:
- email: Core email functionality (client, collector, sender)
- parsing: HTML parsing and text extraction
- forwarding: Email forwarding to Telegram (telegram_client, classifier, monitor)
- utils: Common utilities (logger, date, MIME)
- types: Type definitions and enums
"""

# Import from email submodule
from .email import OutlookClient, MailCollector, MailSender

# Import from parsing submodule
from .parsing import (
    HTMLExtractor, 
    extract_text_from_html,
    parse_attachment_with_docling,
    extract_attachment_text,
    is_docling_supported,
)

# Import from forwarding submodule
from .forwarding import TelegramClient, EmailClassifier, EmailMonitor

# Import from types
from .types import EmailType

__all__ = [
    'OutlookClient',
    'MailCollector',
    'MailSender',
    'HTMLExtractor',
    'extract_text_from_html',
    'parse_attachment_with_docling',
    'extract_attachment_text',
    'is_docling_supported',
    'TelegramClient',
    'EmailClassifier',
    'EmailType',
    'EmailMonitor',
]
