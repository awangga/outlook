"""Mail parser package: provides Outlook client + collector/sender utilities."""

from .client import OutlookClient
from .collector import MailCollector
from .sender import MailSender

__all__ = [
    'OutlookClient',
    'MailCollector',
    'MailSender',
]
