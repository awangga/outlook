"""Email modules: client, collector, and sender for Outlook/OWA mailboxes."""

from .client import OutlookClient
from .collector import MailCollector
from .sender import MailSender

__all__ = [
    'OutlookClient',
    'MailCollector',
    'MailSender',
]

