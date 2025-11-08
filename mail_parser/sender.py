from .client import OutlookClient
import logging
from typing import Dict, List

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


class MailSender:
    """A class for sending emails.

    This class provides a high-level interface for sending individual and bulk
    emails. It handles authentication with the SMTP server and abstracts the
    complexities of email sending.

    Attributes:
        mail (OutlookClient): An instance of the low-level Outlook client.
        username (str): The username for the email account.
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
            logger.info(f"✅ Авторизация для отправки: {username}")
        except Exception as e:
            logger.error(f"❌ Ошибка авторизации: {e}")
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
            html (bool): True if the body contains HTML content. Defaults to False.

        Returns:
            bool: True if the email was sent successfully, False otherwise.
        """
        try:
            # Если HTML, добавляем обёртку
            if html and not body.startswith('<html'):
                body = f"<html><body>{body}</body></html>"

            self.mail.sendEmail(to, subject, body)
            logger.info(f"✅ Письмо отправлено: {to}")
            return True

        except Exception as e:
            logger.error(f"❌ Ошибка отправки письма {to}: {e}")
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
            html (bool): True if the body contains HTML content. Defaults to False.

        Returns:
            Dict[str, bool]: A dictionary where keys are recipient emails and values
                             indicate whether the email was sent successfully.
        """
        results = {}

        logger.info(f"📤 Начало массовой рассылки: {len(recipients)} получателей")

        for i, recipient in enumerate(recipients, 1):
            success = self.send_email(recipient, subject, body, html)
            results[recipient] = success

            if i % 10 == 0:
                logger.info(f"⏳ Отправлено {i}/{len(recipients)} писем...")

        success_count = sum(results.values())
        logger.info(f"✅ Успешно отправлено: {success_count}/{len(recipients)}")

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
            add_prefix (bool): If True, adds "Fwd: " to the subject. Defaults to True.

        Returns:
            bool: True if the email was forwarded successfully, False otherwise.
        """
        subject = original_email['subject']
        if add_prefix and not subject.startswith('Fwd:'):
            subject = f"Fwd: {subject}"

        # Формируем тело с информацией об оригинале
        body = f"""
---------- Переслано ----------
От: {original_email['from']}
Дата: {original_email['date']}
Тема: {original_email['subject']}

{original_email['body']}
"""

        return self.send_email(to, subject, body)
