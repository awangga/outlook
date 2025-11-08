from .client import OutlookClient
import json
import csv
import logging
import re
from datetime import datetime, timedelta, timezone
from email.header import decode_header
from email.utils import getaddresses, parsedate_to_datetime
from pathlib import Path
from typing import Dict, List, Optional
import unicodedata

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


class MailCollector:
    """A class to authorize, collect, and process incoming emails.

    This class provides a high-level interface for fetching emails from an IMAP
    server, parsing them into a structured format, and saving them to various
    file types like JSON or CSV. It handles authentication, folder selection,
    and filtering of emails based on different criteria.

    Attributes:
        mail (OutlookClient): An instance of the low-level Outlook client.
        username (str): The username for the email account.
    """

    def __init__(self, username: str, password: str):
        """Initializes the MailCollector and authorizes the user.

        Args:
            username (str): The username for the email account (without domain for owa.mos.ru).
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
            Exception: If the authorization fails.
        """
        try:
            self.mail.login(username, password)
            logger.info(f"✅ Успешная авторизация: {username}")
        except Exception as e:
            logger.error(f"❌ Ошибка авторизации: {e}")
            raise

    def select_folder(self, folder: str = 'Inbox') -> None:
        """Selects a mailbox folder.

        Args:
            folder (str): The name of the folder to select (e.g., 'Inbox', 'Sent Items').

        Raises:
            Exception: If the folder selection fails.
        """
        try:
            self.mail.select(folder)
            logger.info(f"📂 Выбрана папка: {folder}")
        except Exception as e:
            logger.error(f"❌ Ошибка выбора папки '{folder}': {e}")
            raise

    def get_all_emails(
        self,
        folder: str = 'Inbox',
        limit: Optional[int] = None,
        only_unread: bool = False,
        include_headers: bool = False
    ) -> List[Dict]:
        """Gets all emails from a specified folder.

        Args:
            folder (str): The folder to fetch emails from. Defaults to 'Inbox'.
            limit (Optional[int]): The maximum number of emails to fetch. If None, all emails are fetched. Defaults to None.
            only_unread (bool): If True, fetches only unread emails. Defaults to False.
            include_headers (bool): If True, includes full email headers in the result. Defaults to False.

        Returns:
            List[Dict]: A list of dictionaries, where each dictionary represents an email.
        """
        self.select_folder(folder)

        # Получаем список ID
        if only_unread:
            email_ids = self.mail.unreadIds()
            logger.info(f"📬 Найдено непрочитанных писем: {len(email_ids)}")
        else:
            email_ids = self.mail.allIds()
            logger.info(f"📧 Всего писем в папке '{folder}': {len(email_ids)}")

        # Фильтруем пустые ID
        email_ids = [eid for eid in email_ids if eid and eid != b'']

        # Ограничиваем количество
        if limit:
            email_ids = email_ids[:limit]
            logger.info(f"📊 Ограничение: обработка {limit} писем")

        # Собираем письма
        emails = []
        for i, email_id in enumerate(email_ids, 1):
            try:
                email_data = self._parse_email(email_id, include_headers=include_headers)
                emails.append(email_data)

                if i % 10 == 0:
                    logger.info(f"⏳ Обработано {i}/{len(email_ids)} писем...")

            except Exception as e:
                id_str = email_id.decode('utf-8') if isinstance(email_id, bytes) else str(email_id)
                logger.error(f"❌ Ошибка обработки письма {id_str}: {e}")
                continue

        logger.info(f"✅ Собрано писем: {len(emails)}")
        return emails

    def get_emails_since(
        self,
        days: int,
        folder: str = 'Inbox',
        only_unread: bool = False,
        include_headers: bool = False
    ) -> List[Dict]:
        """Gets emails from the last N days.

        Args:
            days (int): The number of days to look back.
            folder (str): The folder to fetch emails from. Defaults to 'Inbox'.
            only_unread (bool): If True, fetches only unread emails. Defaults to False.
            include_headers (bool): If True, includes full email headers in the result. Defaults to False.

        Returns:
            List[Dict]: A list of emails.
        """
        self.select_folder(folder)

        if only_unread:
            email_ids = self.mail.unreadIdsSince(days)
            logger.info(f"📬 Непрочитанных писем за {days} дней: {len(email_ids)}")
        else:
            email_ids = self.mail.allIdsSince(days)
            logger.info(f"📧 Всего писем за {days} дней: {len(email_ids)}")

        # Фильтруем пустые ID
        email_ids = [eid for eid in email_ids if eid and eid != b'']

        emails = []
        for email_id in email_ids:
            try:
                email_data = self._parse_email(email_id, include_headers=include_headers)
                emails.append(email_data)
            except Exception as e:
                logger.error(f"❌ Ошибка: {e}")
                continue

        return emails

    def search_emails(
        self,
        subject_pattern: str = '',
        body_pattern: str = '',
        from_pattern: str = '',
        folder: str = 'Inbox',
        days: Optional[int] = None,
        include_headers: bool = False
    ) -> List[Dict]:
        """Searches for emails based on patterns.

        Args:
            subject_pattern (str): The pattern to search for in the subject. Defaults to ''.
            body_pattern (str): The pattern to search for in the body. Defaults to ''.
            from_pattern (str): The pattern to search for in the sender's address. Defaults to ''.
            folder (str): The folder to search in. Defaults to 'Inbox'.
            days (Optional[int]): Search in the last N days. None means all time. Defaults to None.
            include_headers (bool): If True, includes full email headers in the result. Defaults to False.

        Returns:
            List[Dict]: A list of found emails.
        """
        # Получаем письма
        if days:
            emails = self.get_emails_since(days, folder, include_headers=include_headers)
        else:
            emails = self.get_all_emails(folder, include_headers=include_headers)

        # Фильтруем
        filtered = []
        for email in emails:
            match = True

            if subject_pattern:
                if subject_pattern.lower() not in email['subject'].lower():
                    match = False

            if body_pattern:
                if body_pattern.lower() not in email['body'].lower():
                    match = False

            if from_pattern:
                if from_pattern.lower() not in email['from'].lower():
                    match = False

            if match:
                filtered.append(email)

        logger.info(f"🔍 Найдено писем по критериям: {len(filtered)}")
        return filtered

    def _decode_mime_value(self, value: Optional[str]) -> str:
        """Decodes MIME-encoded strings (e.g., attachment names).

        Args:
            value (Optional[str]): The MIME-encoded string.

        Returns:
            str: The decoded string.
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

    def _parse_addresses(self, header_value: Optional[str]) -> List[Dict[str, str]]:
        """Parses a header string into a structured list of addresses.

        Args:
            header_value (Optional[str]): The header string containing email addresses.

        Returns:
            List[Dict[str, str]]: A list of dictionaries, each representing an address.
        """
        if not header_value:
            return []
        addresses = []
        for name, email_address in getaddresses([header_value]):
            # Декодируем MIME-заголовки (=?utf-8?...?=) для корректного отображения имен
            decoded_name = self._decode_mime_value(name) if name else ''

            display = email_address or ''
            if decoded_name and email_address:
                display = f"{decoded_name} <{email_address}>"
            elif decoded_name:
                display = decoded_name
            addresses.append({
                'name': decoded_name,
                'email': email_address or '',
                'display': display
            })
        return addresses

    def _decode_part_payload(self, part) -> str:
        """Decodes the payload of an email part.

        Args:
            part: The email part.

        Returns:
            str: The decoded payload as a string.
        """
        payload = part.get_payload(decode=True)
        charset = part.get_content_charset() or 'utf-8'
        if payload is None:
            payload = part.get_payload()
            return payload if isinstance(payload, str) else ''
        if isinstance(payload, bytes):
            try:
                return payload.decode(charset, errors='ignore')
            except LookupError:
                return payload.decode('utf-8', errors='ignore')
        return str(payload)

    def _extract_body_content(self, email_message) -> str:
        """Extracts the body content, prioritizing plain text over HTML.

        Args:
            email_message: The email message object.

        Returns:
            str: The extracted body content.
        """
        plain_parts: List[str] = []
        html_parts: List[str] = []

        if email_message.is_multipart():
            for part in email_message.walk():
                content_type = (part.get_content_type() or '').lower()
                disposition = (part.get('Content-Disposition') or '').lower()
                filename = part.get_filename()

                if 'attachment' in disposition:
                    continue
                if filename and 'inline' in disposition:
                    continue

                if content_type == 'text/plain':
                    plain_parts.append(self._decode_part_payload(part))
                elif content_type == 'text/html':
                    html_parts.append(self._decode_part_payload(part))
        else:
            content_type = (email_message.get_content_type() or '').lower()
            if content_type == 'text/plain':
                plain_parts.append(self._decode_part_payload(email_message))
            elif content_type == 'text/html':
                html_parts.append(self._decode_part_payload(email_message))
            else:
                plain_parts.append(self._decode_part_payload(email_message))

        if plain_parts:
            return '\n'.join(filter(None, plain_parts)).strip()
        if html_parts:
            return '\n'.join(filter(None, html_parts)).strip()

        fallback = self.mail.mailbody() or ''
        return fallback.strip()

    def _extract_attachments(self, email_message) -> List[Dict[str, object]]:
        """Extracts attachment metadata without downloading the files.

        Args:
            email_message: The email message object.

        Returns:
            List[Dict[str, object]]: A list of dictionaries, each representing an attachment.
        """
        attachments: List[Dict[str, object]] = []
        for part in email_message.walk():
            disposition = (part.get('Content-Disposition') or '').lower()
            filename = part.get_filename()
            is_attachment = 'attachment' in disposition or bool(filename)
            if not is_attachment:
                continue

            # Не декодируем payload для подсчета размера - избегаем загрузки больших файлов в память
            # Считаем размер закодированных данных (base64) вместо декодирования
            encoded_payload = part.get_payload(decode=False) or ''
            size_bytes = len(encoded_payload.encode('utf-8') if isinstance(encoded_payload, str) else encoded_payload)

            attachments.append({
                'filename': self._decode_mime_value(filename),
                'content_type': part.get_content_type(),
                'size_bytes': size_bytes,
                'is_inline': 'inline' in disposition and 'attachment' not in disposition,
                'content_id': (part.get('Content-ID') or '').strip('<>'),
                'disposition': disposition or ''
            })

        return attachments

    def _collect_headers(self, email_message) -> List[Dict[str, str]]:
        """Collects all headers from an email message.

        Args:
            email_message: The email message object.

        Returns:
            List[Dict[str, str]]: A list of dictionaries, each representing a header.
        """
        return [{'name': name, 'value': str(value)} for name, value in email_message.items()]

    def _normalize_date(self, date_raw: Optional[str]) -> Optional[datetime]:
        """Normalizes a raw date string into a timezone-aware datetime object.

        Args:
            date_raw (Optional[str]): The raw date string from the email header.

        Returns:
            Optional[datetime]: A timezone-aware datetime object, or None if parsing fails.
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

    def _sanitize_filename_component(self, text: str, fallback: str, max_len: int) -> str:
        """Sanitizes a string to be used as a filename component.

        This function supports international characters.

        Args:
            text (str): The string to sanitize.
            fallback (str): The fallback string to use if the sanitized string is empty.
            max_len (int): The maximum length of the sanitized string.

        Returns:
            str: The sanitized string.
        """
        sanitized = (text or '').strip()
        if not sanitized:
            sanitized = fallback

        # Нормализация Unicode (NFD -> NFC) для корректной обработки акцентов
        sanitized = unicodedata.normalize('NFC', sanitized)

        # Заменяем пробелы на подчеркивания
        sanitized = re.sub(r'\s+', '_', sanitized)

        # Более широкий whitelist: оставляем буквы (всех языков), цифры, точки, плюсы, дефисы, подчеркивания
        # Используем Unicode categories: L (letters), N (numbers)
        def is_safe_char(c):
            category = unicodedata.category(c)
            # L* - все буквы, N* - все цифры, плюс разрешённые символы
            return category.startswith('L') or category.startswith('N') or c in '._+-'

        sanitized = ''.join(c for c in sanitized if is_safe_char(c))

        # Убираем дефисы/подчеркивания по краям
        sanitized = sanitized.strip('_-') or fallback
        return sanitized[:max_len] or fallback

    def _build_email_filename(self, email_data: Dict) -> str:
        """Builds a safe filename for an email.

        The filename is composed of the email subject, date, and a unique ID.

        Args:
            email_data (Dict): A dictionary containing email data.

        Returns:
            str: A safe filename string.
        """
        date_source = email_data.get('date_iso') or email_data.get('date')
        if not date_source:
            date_source = datetime.now(timezone.utc).isoformat()
        date_source = date_source.replace(':', '-').replace(' ', '_')

        subject_fragment = self._sanitize_filename_component(
            email_data.get('subject') or '', 'message', 80
        )
        date_fragment = self._sanitize_filename_component(date_source, 'date', 40)
        id_fragment = self._sanitize_filename_component(str(email_data.get('id', 'id')), 'id', 24)

        return f"{subject_fragment}__{date_fragment}__{id_fragment}.json"

    def _parse_email(self, email_id: bytes, include_headers: bool = False) -> Dict:
        """Parses a single email into a dictionary.

        Args:
            email_id (bytes): The ID of the email to parse.
            include_headers (bool): If True, includes full email headers in the result.

        Returns:
            Dict: A dictionary containing the parsed email data.
        """
        self.mail.getEmail(email_id)
        email_message = self.mail.mailall()

        # Декодируем ID и подготавливаем вспомогательные данные
        id_str = email_id.decode('utf-8') if isinstance(email_id, bytes) else str(email_id)
        attachments = self._extract_attachments(email_message)
        parsed_date = self._normalize_date(self.mail.maildate())
        raw_email = getattr(self.mail, 'raw_email', b'') or b''
        body_content = self._extract_body_content(email_message)

        metadata = {
            'message_id': email_message.get('Message-ID', ''),
            'in_reply_to': email_message.get('In-Reply-To', ''),
            'references': email_message.get('References', ''),
            'return_path': self.mail.mailreturnpath() or '',
            'reply_to': self.mail.mailreplyto() or '',
            'received_timestamp': parsed_date.timestamp() if parsed_date else None,
            'size_bytes': len(raw_email),
        }

        result = {
            'id': id_str,
            'from': self.mail.mailfrom(),
            'to': self.mail.mailto(),
            'cc': email_message.get('Cc', '') or '',
            'bcc': email_message.get('Bcc', '') or '',
            'subject': self.mail.mailsubject(),
            'date': self.mail.maildate(),
            'date_iso': parsed_date.isoformat() if parsed_date else None,
            'body': body_content,
            'return_path': metadata['return_path'],
            'reply_to': metadata['reply_to'],
            'has_attachments': bool(attachments),
            'attachments': attachments,
            'addresses': {
                'from': self._parse_addresses(email_message.get('From')),
                'to': self._parse_addresses(email_message.get('To')),
                'cc': self._parse_addresses(email_message.get('Cc')),
                'bcc': self._parse_addresses(email_message.get('Bcc')),
            },
            'metadata': metadata,
        }

        # Включаем заголовки только если явно указано
        if include_headers:
            result['headers'] = self._collect_headers(email_message)

        return result

    def save_to_json(self, emails: List[Dict], filepath: str) -> None:
        """Saves a list of emails to a JSON file.

        Args:
            emails (List[Dict]): The list of emails to save.
            filepath (str): The path to the output JSON file.
        """
        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(emails, f, ensure_ascii=False, indent=2)
            logger.info(f"💾 Письма сохранены в JSON: {filepath}")
        except Exception as e:
            logger.error(f"❌ Ошибка сохранения JSON: {e}")

    def save_emails_as_json_files(self, emails: List[Dict], output_dir: str = 'output') -> List[Path]:
        """Saves each email to a separate JSON file in the specified directory.

        Args:
            emails (List[Dict]): The list of emails to save.
            output_dir (str): The directory where the JSON files will be saved.

        Returns:
            List[Path]: A list of paths to the saved files.
        """
        if not emails:
            logger.warning("⚠️  Нет писем для сохранения")
            return []

        output_path = Path(output_dir)
        output_path.mkdir(parents=True, exist_ok=True)

        saved_files: List[Path] = []
        for email_data in emails:
            filename = self._build_email_filename(email_data)
            file_path = output_path / filename

            # Избегаем перезаписи, добавляем суффикс если файл уже существует
            if file_path.exists():
                stem = file_path.stem
                counter = 1
                while file_path.exists():
                    file_path = output_path / f"{stem}_{counter}.json"
                    counter += 1

            with open(file_path, 'w', encoding='utf-8') as f:
                json.dump(email_data, f, ensure_ascii=False, indent=2)

            saved_files.append(file_path)

        logger.info(
            f"💾 Сохранено {len(saved_files)} отдельных JSON-писем в каталог {output_path.resolve()}"
        )
        return saved_files

    def save_to_csv(self, emails: List[Dict], filepath: str) -> None:
        """Saves a list of emails to a CSV file.

        Args:
            emails (List[Dict]): The list of emails to save.
            filepath (str): The path to the output CSV file.
        """
        if not emails:
            logger.warning("⚠️  Нет писем для сохранения")
            return

        try:
            with open(filepath, 'w', encoding='utf-8', newline='') as f:
                # Поля для CSV
                fields = ['id', 'date', 'from', 'to', 'subject', 'body']
                writer = csv.DictWriter(f, fieldnames=fields, extrasaction='ignore')

                writer.writeheader()
                writer.writerows(emails)

            logger.info(f"💾 Письма сохранены в CSV: {filepath}")
        except Exception as e:
            logger.error(f"❌ Ошибка сохранения CSV: {e}")

    def print_summary(self, emails: List[Dict]) -> None:
        """Prints a summary of the collected emails.

        Args:
            emails (List[Dict]): A list of emails to summarize.
        """
        print(f"\n{'='*80}")
        print(f"📊 СВОДКА: Всего писем: {len(emails)}")
        print(f"{'='*80}\n")

        for i, email in enumerate(emails, 1):
            print(f"{i}. [{email['date']}]")
            print(f"   От: {email['from'][:60]}")
            print(f"   Тема: {email['subject'][:70]}")
            print(f"   Тело: {email['body'][:100]}...")
            print()
