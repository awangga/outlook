from .client import OutlookClient
from typing import Dict, List

try:
    from mail_parser.utils.logger import get_logger  # type: ignore
except ImportError:  # pragma: no cover
    try:
        from outlook_parser.utils.logger import get_logger  # type: ignore
    except ImportError:
        from utils.logger import get_logger  # type: ignore

logger = get_logger(__name__)

class MailSender:
    """A class for sending emails.

    This class provides a high-level interface for sending individual and bulk
    emails. It handles authentication with the SMTP server and abstracts the
    complexities of email sending.
    """
    
    def __init__(self, username: str, password: str):
        """Initializes the MailSender and authorizes the user.

        Args:
            username (str): The username for the email account.
            password (str): The password for the email account.
        """
        self.mail = OutlookClient()
        self.username = username
        self._authorize(username, password)
    
    def _authorize(self, username: str, password: str) -> None:
        """Authorizes the user on the mail server.

        Args:
            username (str): The username for the email account.
            password (str): The password for the email account.

        Raises:
            Exception: If authorization fails.
        """
        try:
            self.mail.login(username, password)
            logger.info(f"✅ Authorized for sending: {username}")
        except Exception as e:
            logger.error(f"❌ Authorization error: {e}")
            raise
    
    def send_email(
        self,
        to: str,
        subject: str,
        body: str,
        html: bool = False
    ) -> bool:
        """Sends an email.

        Args:
            to (str): The recipient's email address.
            subject (str): The subject of the email.
            body (str): The body of the email.
            html (bool): True if the body contains HTML content.

        Returns:
            bool: True if the email was sent successfully, False otherwise.
        """
        try:
            # Add a minimal HTML wrapper when needed.
            if html and not body.startswith('<html'):
                body = f"<html><body>{body}</body></html>"
            
            self.mail.sendEmail(to, subject, body)
            logger.info(f"✅ Email sent: {to}")
            return True
            
        except Exception as e:
            logger.error(f"❌ Send error for {to}: {e}")
            return False
    
    def send_bulk_emails(
        self,
        recipients: List[str],
        subject: str,
        body: str,
        html: bool = False
    ) -> Dict[str, bool]:
        """Sends emails to multiple recipients.

        Args:
            recipients (List[str]): A list of recipient email addresses.
            subject (str): The subject of the email.
            body (str): The body of the email.
            html (bool): True if the body contains HTML content.

        Returns:
            Dict[str, bool]: A dictionary where keys are recipient emails and values
                             indicate whether the email was sent successfully.
        """
        results = {}
        
        logger.info(f"📤 Bulk send started: {len(recipients)} recipients")
        
        for i, recipient in enumerate(recipients, 1):
            success = self.send_email(recipient, subject, body, html)
            results[recipient] = success
            
            if i % 10 == 0:
                logger.info(f"⏳ Sent {i}/{len(recipients)} emails...")

        success_count = sum(results.values())
        logger.info(f"✅ Delivered successfully: {success_count}/{len(recipients)}")
        
        return results
    
    def forward_email(
        self,
        original_email: Dict,
        to: str,
        add_prefix: bool = True
    ) -> bool:
        """Forwards an email.

        Args:
            original_email (Dict): A dictionary containing the original email's data.
            to (str): The recipient's email address.
            add_prefix (bool): If True, adds "Fwd: " to the subject.

        Returns:
            bool: True if the email was forwarded successfully, False otherwise.
        """
        subject = original_email['subject']
        if add_prefix and not subject.startswith('Fwd:'):
            subject = f"Fwd: {subject}"
        
        # Build a body that captures context from the original message.
        body = f"""
---------- Forwarded ----------
From: {original_email['from']}
Date: {original_email['date']}
Subject: {original_email['subject']}

{original_email['body']}
"""
        
        return self.send_email(to, subject, body)
