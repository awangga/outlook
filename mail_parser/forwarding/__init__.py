"""Forwarding modules: Telegram integration, email classification, and monitoring."""

from .telegram_client import TelegramClient
from .email_classifier import EmailClassifier
from .email_monitor import EmailMonitor
from ..types.email_types import EmailType

__all__ = [
    'TelegramClient',
    'EmailClassifier',
    'EmailType',
    'EmailMonitor',
]

