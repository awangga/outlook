"""Email monitoring and forwarding service.

This module provides a service that monitors emails, classifies them,
and forwards relevant messages to Telegram.
"""

import time
from typing import List, Dict, Optional, Set
from datetime import datetime, timedelta
import logging

from ..email.collector import MailCollector
from .telegram_client import TelegramClient
from .email_classifier import EmailClassifier
from ..types.email_types import EmailType

logger = logging.getLogger(__name__)


def _extract_clean_text(html_content: str) -> str:
    """Extract clean text from HTML content.
    
    Args:
        html_content: HTML string or plain text
        
    Returns:
        Clean text without HTML tags
    """
    # Check if content looks like HTML
    if not html_content.strip().startswith('<'):
        # Already plain text
        return html_content.strip()
    
    try:
        from ..parsing.html_extractor import extract_text_from_html
        return extract_text_from_html(html_content).strip()
    except Exception as e:
        logger.debug(f"Failed to extract text from HTML: {e}, using raw content")
        # Fallback: remove HTML tags manually
        import re
        # Remove script and style tags with content
        text = re.sub(r'<script[^>]*>.*?</script>', '', html_content, flags=re.DOTALL | re.IGNORECASE)
        text = re.sub(r'<style[^>]*>.*?</style>', '', text, flags=re.DOTALL | re.IGNORECASE)
        # Remove HTML tags
        text = re.sub(r'<[^>]+>', '', text)
        # Decode HTML entities
        import html as html_module
        text = html_module.unescape(text)
        # Clean up whitespace
        text = '\n'.join(line.strip() for line in text.split('\n') if line.strip())
        return text.strip()


class EmailMonitor:
    """Service for monitoring emails and forwarding to Telegram.
    
    This class monitors an email inbox, classifies incoming emails,
    and forwards them to a Telegram channel based on classification rules.
    """
    
    def __init__(
        self,
        email_collector: MailCollector,
        telegram_client: TelegramClient,
        classifier: Optional[EmailClassifier] = None,
        processed_ids: Optional[Set[str]] = None
    ):
        """Initialize email monitor.
        
        Args:
            email_collector: MailCollector instance for fetching emails
            telegram_client: TelegramClient instance for sending messages
            classifier: EmailClassifier instance (creates default if None)
            processed_ids: Set of already processed email IDs (for deduplication)
        """
        self.collector = email_collector
        self.telegram = telegram_client
        self.classifier = classifier or EmailClassifier()
        self.processed_ids = processed_ids or set()
        
    def process_email(self, email_data: Dict) -> bool:
        """Process a single email and forward to Telegram if needed.
        
        Args:
            email_data: Dictionary containing parsed email data
        
        Returns:
            True if email was forwarded, False otherwise
        """
        email_id = email_data.get("id", "")
        
        # Skip if already processed
        if email_id in self.processed_ids:
            logger.debug(f"Email {email_id} already processed, skipping")
            return False
        
        # Classify email
        email_type = self.classifier.classify(email_data)
        
        # Only forward OPERATIONAL and JOB_ERROR emails
        if email_type not in [EmailType.OPERATIONAL, EmailType.JOB_ERROR]:
            logger.debug(f"Email {email_id} type is {email_type}, skipping forwarding")
            self.processed_ids.add(email_id)
            return False
        
        # Extract email information
        subject = email_data.get("subject", "Без темы")
        from_address = email_data.get("from", "Неизвестный отправитель")
        date = email_data.get("date_iso") or email_data.get("date", "Неизвестная дата")
        body = email_data.get("body", "")
        
        # Clean HTML from body if present
        body_preview = _extract_clean_text(body) if body else None
        if body_preview:
            # Limit preview length
            body_preview = body_preview[:500]
        
        try:
            # Send to Telegram
            self.telegram.send_formatted_email(
                subject=subject,
                from_address=from_address,
                date=str(date),
                email_type=email_type.value,
                body_preview=body_preview
            )
            
            # Mark as processed
            self.processed_ids.add(email_id)
            logger.info(f"✅ Processed and forwarded email {email_id} ({email_type.value})")
            return True
            
        except Exception as e:
            logger.error(f"❌ Failed to forward email {email_id}: {e}")
            return False
    
    def process_emails(self, emails: List[Dict]) -> Dict[str, int]:
        """Process multiple emails.
        
        Args:
            emails: List of email dictionaries
        
        Returns:
            Dictionary with statistics: {'processed': int, 'forwarded': int, 'skipped': int}
        """
        stats = {
            'processed': 0,
            'forwarded': 0,
            'skipped': 0
        }
        
        for email_data in emails:
            stats['processed'] += 1
            
            if self.process_email(email_data):
                stats['forwarded'] += 1
            else:
                stats['skipped'] += 1
        
        return stats
    
    def monitor_recent_emails(
        self,
        days: int = 1,
        folder: str = "Inbox",
        only_unread: bool = False
    ) -> Dict[str, int]:
        """Monitor and process recent emails.
        
        Args:
            days: Number of days to look back
            folder: Email folder to monitor
            only_unread: If True, only process unread emails
        
        Returns:
            Dictionary with processing statistics
        """
        logger.info(f"🔍 Monitoring emails from last {days} days in folder '{folder}'")
        
        # Get emails with headers for classification and clean text extraction
        emails = self.collector.get_emails_since(
            days=days,
            folder=folder,
            only_unread=only_unread,
            include_headers=True,
            use_html_extractor=True  # Extract clean text from HTML bodies
        )
        
        logger.info(f"📧 Found {len(emails)} emails to process")
        
        # Process emails
        stats = self.process_emails(emails)
        
        logger.info(
            f"📊 Processing complete: "
            f"processed={stats['processed']}, "
            f"forwarded={stats['forwarded']}, "
            f"skipped={stats['skipped']}"
        )
        
        return stats
    
    def monitor_all_emails(
        self,
        folder: str = "Inbox",
        limit: Optional[int] = None
    ) -> Dict[str, int]:
        """Monitor and process all emails in folder.
        
        Args:
            folder: Email folder to monitor
            limit: Maximum number of emails to process (None for all)
        
        Returns:
            Dictionary with processing statistics
        """
        logger.info(f"🔍 Monitoring all emails in folder '{folder}'")
        
        # Get all emails with headers for classification and clean text extraction
        emails = self.collector.get_all_emails(
            folder=folder,
            limit=limit,
            include_headers=True,
            use_html_extractor=True  # Extract clean text from HTML bodies
        )
        
        logger.info(f"📧 Found {len(emails)} emails to process")
        
        # Process emails
        stats = self.process_emails(emails)
        
        logger.info(
            f"📊 Processing complete: "
            f"processed={stats['processed']}, "
            f"forwarded={stats['forwarded']}, "
            f"skipped={stats['skipped']}"
        )
        
        return stats
    
    def run_continuous_monitoring(
        self,
        check_interval: int = 300,
        folder: str = "Inbox",
        days: int = 1
    ):
        """Run continuous monitoring loop.
        
        This method runs indefinitely, checking for new emails at regular intervals.
        
        Args:
            check_interval: Interval between checks in seconds (default: 5 minutes)
            folder: Email folder to monitor
            days: Number of days to look back on each check
        """
        logger.info(
            f"🔄 Starting continuous monitoring: "
            f"folder={folder}, interval={check_interval}s, days={days}"
        )
        
        try:
            while True:
                try:
                    self.monitor_recent_emails(days=days, folder=folder, only_unread=True)
                except Exception as e:
                    logger.error(f"❌ Error during monitoring cycle: {e}")
                
                logger.info(f"⏳ Waiting {check_interval} seconds until next check...")
                time.sleep(check_interval)
                
        except KeyboardInterrupt:
            logger.info("🛑 Monitoring stopped by user")

