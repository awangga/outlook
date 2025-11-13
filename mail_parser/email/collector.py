from .client import OutlookClient
import json
import csv
from datetime import datetime, timedelta, timezone
from email.utils import getaddresses
from pathlib import Path
from typing import Dict, List, Optional

from ..utils.logger import get_logger
from ..utils.date_utils import normalize_email_date
from ..utils.mime_utils import decode_mime_header

logger = get_logger(__name__)


class MailCollector:
    """A class to authorize, collect, and process incoming emails.

    This class provides a high-level interface for fetching emails from an IMAP
    server, parsing them into a structured format, and saving them to various
    file types like JSON or CSV. It handles authentication, folder selection,
    and filtering of emails based on different criteria.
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
            logger.info(f"✅ Authorization successful: {username}")
        except Exception as e:
            logger.error(f"❌ Authorization error: {e}")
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
            logger.info(f"📂 Folder selected: {folder}")
        except Exception as e:
            logger.error(f"❌ Folder selection error '{folder}': {e}")
            raise
    
    def get_all_emails(
        self, 
        folder: str = 'Inbox',
        limit: Optional[int] = None,
        only_unread: bool = False,
        include_headers: bool = False,
        use_html_extractor: bool = False,
        parse_attachments: bool = False
    ) -> List[Dict]:
        """Gets all emails from a specified folder.

        Args:
            folder (str): The folder to fetch emails from.
            limit (Optional[int]): The maximum number of emails to fetch. None means all.
            only_unread (bool): If True, fetches only unread emails.
            include_headers (bool): If True, includes full email headers in the result.
            use_html_extractor (bool): If True, uses HTMLExtractor to extract clean text from HTML bodies.
            parse_attachments (bool): If True, extracts text content from attachments using Docling.

        Returns:
            List[Dict]: A list of dictionaries, where each dictionary represents an email.
        """
        self.select_folder(folder)
        
        # Get the list of message IDs in the folder.
        if only_unread:
            email_ids = self.mail.unreadIds()
            logger.info(f"📬 Unread messages found: {len(email_ids)}")
        else:
            email_ids = self.mail.allIds()
            logger.info(f"📧 Total messages in folder '{folder}': {len(email_ids)}")
        
        # Filter out empty IDs returned by the server.
        email_ids = [eid for eid in email_ids if eid and eid != b'']
        
        # Limit how many messages to process when requested (favor the newest ones).
        if limit:
            email_ids = email_ids[-limit:]
            logger.info(f"📊 Limit in effect: processing {len(email_ids)} most recent messages")
        
        # Collect and parse the messages.
        emails = []
        for i, email_id in enumerate(email_ids, 1):
            try:
                email_data = self._parse_email(
                    email_id, 
                    include_headers=include_headers, 
                    use_html_extractor=use_html_extractor,
                    parse_attachments=parse_attachments
                )
                emails.append(email_data)
                
                if i % 10 == 0:
                    logger.info(f"⏳ Processed {i}/{len(email_ids)} messages...")
                    
            except Exception as e:
                id_str = email_id.decode('utf-8') if isinstance(email_id, bytes) else str(email_id)
                logger.error(f"❌ Message processing error {id_str}: {e}")
                continue
        
        logger.info(f"✅ Collected messages: {len(emails)}")
        return self._sort_emails_latest_first(emails)
    
    def get_emails_since(
        self, 
        days: int, 
        folder: str = 'Inbox',
        only_unread: bool = False,
        include_headers: bool = False,
        use_html_extractor: bool = False,
        parse_attachments: bool = False
    ) -> List[Dict]:
        """Gets emails from the last N days.

        Args:
            days (int): The number of days to look back.
            folder (str): The folder to fetch emails from.
            only_unread (bool): If True, fetches only unread emails.
            include_headers (bool): If True, includes full email headers in the result.
            use_html_extractor (bool): If True, uses HTMLExtractor to extract clean text from HTML bodies.
            parse_attachments (bool): If True, extracts text content from attachments using Docling.

        Returns:
            List[Dict]: A list of emails.
        """
        self.select_folder(folder)
        
        if only_unread:
            email_ids = self.mail.unreadIdsSince(days)
            logger.info(f"📬 Unread messages during the last {days} days: {len(email_ids)}")
        else:
            email_ids = self.mail.allIdsSince(days)
            logger.info(f"📧 Total messages during the last {days} days: {len(email_ids)}")
        
        # Remove empty IDs before parsing.
        email_ids = [eid for eid in email_ids if eid and eid != b'']
        
        emails = []
        for email_id in email_ids:
            try:
                email_data = self._parse_email(
                    email_id, 
                    include_headers=include_headers, 
                    use_html_extractor=use_html_extractor,
                    parse_attachments=parse_attachments
                )
                emails.append(email_data)
            except Exception as e:
                logger.error(f"❌ Error while parsing message: {e}")
                continue
        
        return self._sort_emails_latest_first(emails)
    
    def search_emails(
        self,
        subject_pattern: str = '',
        body_pattern: str = '',
        from_pattern: str = '',
        folder: str = 'Inbox',
        days: Optional[int] = None,
        include_headers: bool = False,
        limit: Optional[int] = None,
        use_html_extractor: bool = False,
        parse_attachments: bool = False,
    ) -> List[Dict]:
        """Searches for emails based on patterns.

        Args:
            subject_pattern (str): The pattern to search for in the subject.
            body_pattern (str): The pattern to search for in the body.
            from_pattern (str): The pattern to search for in the sender's address.
            folder (str): The folder to search in.
            days (Optional[int]): Search in the last N days. None means all time.
            include_headers (bool): If True, includes full email headers in the result.
            limit (Optional[int]): Maximum number of results to return (newest first).
            use_html_extractor (bool): If True, uses HTMLExtractor to extract clean text from HTML bodies.
            parse_attachments (bool): If True, extracts text content from attachments using Docling.

        Returns:
            List[Dict]: A list of found emails.
        """
        self.select_folder(folder)

        def _quote(value: str) -> str:
            escaped = value.replace('"', '\\"')
            return f'"{escaped}"'

        criteria: List[str] = ['ALL']
        if days is not None:
            criteria.extend(['SINCE', self.mail.since_date(days)])
        if subject_pattern:
            criteria.extend(['SUBJECT', _quote(subject_pattern)])
        if body_pattern:
            criteria.extend(['BODY', _quote(body_pattern)])
        if from_pattern:
            criteria.extend(['FROM', _quote(from_pattern)])

        email_ids = self.mail.searchIds(*criteria)
        email_ids = [eid for eid in email_ids if eid and eid != b'']

        if limit:
            email_ids = email_ids[-limit:]

        emails: List[Dict] = []
        for email_id in email_ids:
            try:
                emails.append(self._parse_email(
                    email_id, 
                    include_headers=include_headers, 
                    use_html_extractor=use_html_extractor,
                    parse_attachments=parse_attachments
                ))
            except Exception as exc:
                logger.error(f"❌ Error while parsing message: {exc}")
                continue

        sorted_filtered = self._sort_emails_latest_first(emails)
        logger.info(f"🔍 Messages matching criteria: {len(sorted_filtered)}")
        return sorted_filtered

    def _decode_mime_value(self, value: Optional[str]) -> str:
        """Decodes MIME-encoded strings (e.g., attachment names).

        Args:
            value (Optional[str]): The MIME-encoded string.

        Returns:
            str: The decoded string.
        """
        return decode_mime_header(value)

    def _parse_addresses(self, header_value: Optional[str]) -> List[Dict[str, str]]:
        """Parses a header string into a structured list of addresses.

        Args:
            header_value (Optional[str]): The header string containing email addresses.

        Returns:
            List[Dict[str, str]]: A list of dictionaries, each representing an address.
        """
        from ..utils.mime_utils import parse_email_addresses
        return parse_email_addresses(header_value, decode_names=True)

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

    def _extract_body_content(self, email_message, use_html_extractor: bool = False) -> str:
        """Extracts the body content, prioritizing plain text over HTML.

        Args:
            email_message: The email message object.
            use_html_extractor: If True, use HTMLExtractor for HTML bodies to get clean text.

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
            html_body = '\n'.join(filter(None, html_parts)).strip()
            if use_html_extractor:
                try:
                    from mail_parser.parsing.html_extractor import extract_text_from_html
                    return extract_text_from_html(html_body)
                except Exception as e:
                    logger.debug(f"Failed to use HTMLExtractor: {e}, returning raw HTML")
            return html_body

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

            # Keep the payload encoded to estimate size without loading large files into memory.
            # Measure the size of the encoded (base64) data instead of decoding it.
            encoded_payload = part.get_payload(decode=False) or ''
            if isinstance(encoded_payload, str):
                size_bytes = len(encoded_payload)
            else:
                size_bytes = len(encoded_payload)
            
            attachments.append({
                'filename': self._decode_mime_value(filename),
                'content_type': part.get_content_type(),
                'size_bytes': size_bytes,
                'is_inline': 'inline' in disposition and 'attachment' not in disposition,
                'content_id': (part.get('Content-ID') or '').strip('<>'),
                'disposition': disposition or ''
            })

        return attachments
    
    def _enrich_attachments_with_content(
        self, 
        email_message, 
        attachments: List[Dict[str, object]]
    ) -> List[Dict[str, object]]:
        """Enrich attachment metadata with extracted text content using Docling.
        
        Args:
            email_message: The email message object
            attachments: List of attachment metadata dictionaries
            
        Returns:
            List of attachment dictionaries with added 'extracted_text' field
        """
        from ..parsing.attachment_parser import extract_attachment_text
        
        enriched = []
        for attachment in attachments:
            # Try to extract attachment data from email message
            filename = attachment.get('filename', '')
            content_type = attachment.get('content_type', '')
            
            # Find the corresponding part in email message
            attachment_data = None
            for part in email_message.walk():
                part_filename = part.get_filename()
                if part_filename and self._decode_mime_value(part_filename) == filename:
                    try:
                        attachment_data = part.get_payload(decode=True)
                        break
                    except Exception as e:
                        logger.debug(f"Failed to decode attachment {filename}: {e}")
                        break
            
            if attachment_data:
                # Extract text using Docling
                extracted_text = extract_attachment_text(
                    attachment_data=attachment_data,
                    filename=filename,
                    content_type=content_type,
                    use_docling=True,
                    max_text_length=10000  # Limit to 10KB per attachment
                )
                
                if extracted_text:
                    attachment['extracted_text'] = extracted_text
                    attachment['text_extracted'] = True
                else:
                    attachment['text_extracted'] = False
            else:
                attachment['text_extracted'] = False
            
            enriched.append(attachment)
        
        return enriched

    def _collect_headers(self, email_message) -> Dict[str, str]:
        """Collects all headers from an email message.

        Args:
            email_message: The email message object.

        Returns:
            Dict[str, str]: A dictionary mapping header names to values.
                           For multiple headers with the same name, values are joined with commas.
        """
        headers = {}
        for name, value in email_message.items():
            # Handle multiple headers with the same name
            if name in headers:
                headers[name] = f"{headers[name]}, {str(value)}"
            else:
                headers[name] = str(value)
        return headers

    def _email_sort_key(self, email: Dict) -> float:
        """Returns a sortable timestamp (in seconds) for an email dict."""
        metadata = email.get('metadata') or {}
        timestamp = metadata.get('received_timestamp')
        if timestamp is not None:
            return float(timestamp)
        date_iso = email.get('date_iso')
        if date_iso:
            try:
                return datetime.fromisoformat(date_iso).timestamp()
            except ValueError:
                pass
        date_raw = email.get('date')
        if date_raw:
            normalized = self._normalize_date(date_raw)
            if normalized:
                return normalized.timestamp()
        return 0.0

    def _sort_emails_latest_first(self, emails: List[Dict]) -> List[Dict]:
        """Sorts emails so the newest entries align with the mailbox view."""
        return sorted(emails, key=self._email_sort_key, reverse=True)

    def _normalize_date(self, date_raw: Optional[str]) -> Optional[datetime]:
        """Normalizes a raw date string into a timezone-aware datetime object.

        Args:
            date_raw (Optional[str]): The raw date string from the email header.

        Returns:
            Optional[datetime]: A timezone-aware datetime object, or None if parsing fails.
        """
        return normalize_email_date(date_raw)

    def _sanitize_filename_component(self, text: str, fallback: str, max_len: int) -> str:
        """Sanitizes a string to be used as a filename component.

        This function supports international characters.
        Uses the utility function from utils.mime_utils.

        Args:
            text (str): The string to sanitize.
            fallback (str): The fallback string to use if the sanitized string is empty.
            max_len (int): The maximum length of the sanitized string.

        Returns:
            str: The sanitized string.
        """
        from ..utils.mime_utils import sanitize_filename
        return sanitize_filename(text, fallback=fallback, max_len=max_len)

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
    
    def _parse_email(
        self, 
        email_id: bytes, 
        include_headers: bool = False, 
        use_html_extractor: bool = False,
        parse_attachments: bool = False
    ) -> Dict:
        """Parses a single email into a dictionary.

        Args:
            email_id (bytes): The ID of the email to parse.
            include_headers (bool): If True, includes full email headers in the result.
            use_html_extractor (bool): If True, uses HTMLExtractor to extract clean text from HTML bodies.
            parse_attachments (bool): If True, extracts text content from attachments using Docling.

        Returns:
            Dict: A dictionary containing the parsed email data.
        """
        self.mail.getEmail(email_id)
        email_message = self.mail.mailall()

        # Decode the ID string and prepare helper structures.
        id_str = email_id.decode('utf-8') if isinstance(email_id, bytes) else str(email_id)
        attachments = self._extract_attachments(email_message)
        parsed_date = self._normalize_date(self.mail.maildate())
        raw_email = getattr(self.mail, 'raw_email', b'') or b''
        body_content = self._extract_body_content(email_message, use_html_extractor=use_html_extractor)
        
        # Extract attachment content if requested
        if parse_attachments and attachments:
            attachments = self._enrich_attachments_with_content(email_message, attachments)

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

        # Include raw headers only when explicitly requested.
        # Headers are returned as a dict for compatibility with EmailClassifier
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
            target_path = Path(filepath)
            target_path.parent.mkdir(parents=True, exist_ok=True)
            with target_path.open('w', encoding='utf-8') as f:
                json.dump(emails, f, ensure_ascii=False, indent=2)
            logger.info(f"💾 Emails saved to JSON: {target_path}")
        except Exception as e:
            logger.error(f"❌ JSON save error: {e}")

    def save_emails_as_json_files(self, emails: List[Dict], output_dir: str = 'output') -> List[Path]:
        """Saves each email to a separate JSON file in the specified directory.

        Args:
            emails (List[Dict]): The list of emails to save.
            output_dir (str): The directory where the JSON files will be saved.

        Returns:
            List[Path]: A list of paths to the saved files.
        """
        if not emails:
            logger.warning("⚠️  No emails to save")
            return []

        output_path = Path(output_dir)
        output_path.mkdir(parents=True, exist_ok=True)

        saved_files: List[Path] = []
        for email_data in emails:
            filename = self._build_email_filename(email_data)
            file_path = output_path / filename

            # Avoid overwriting files by appending an incremental suffix when needed.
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
            f"💾 Saved {len(saved_files)} individual JSON emails to {output_path.resolve()}"
        )
        return saved_files
    
    def save_to_csv(self, emails: List[Dict], filepath: str) -> None:
        """Saves a list of emails to a CSV file.

        Args:
            emails (List[Dict]): The list of emails to save.
            filepath (str): The path to the output CSV file.
        """
        if not emails:
            logger.warning("⚠️  No emails to save")
            return
        
        try:
            # Create parent directories if they don't exist (mirroring save_to_json)
            target_path = Path(filepath)
            target_path.parent.mkdir(parents=True, exist_ok=True)
            
            with open(filepath, 'w', encoding='utf-8', newline='') as f:
                # CSV fields to persist
                fields = ['id', 'date', 'from', 'to', 'subject', 'body']
                writer = csv.DictWriter(f, fieldnames=fields, extrasaction='ignore')
                
                writer.writeheader()
                writer.writerows(emails)
            
            logger.info(f"💾 Emails saved to CSV: {filepath}")
        except Exception as e:
            logger.error(f"❌ CSV save error: {e}")
    
    def print_summary(self, emails: List[Dict], verbose: bool = False) -> None:
        """Prints a summary of the collected emails.

        Args:
            emails (List[Dict]): A list of emails to summarize.
            verbose (bool): If True, logs per-message details (use cautiously).
        """
        logger.info("📊 SUMMARY: total emails: %s", len(emails))

        if not verbose:
            return

        summary_lines = ["", "=" * 80]
        for i, email in enumerate(emails, 1):
            summary_lines.extend([
                f"{i}. [{email['date']}]",
                f"   From: {email['from'][:60]}",
                f"   Subject: {email['subject'][:70]}",
                f"   Body: {email['body'][:100]}...",
                "",
            ])

        logger.info("\n".join(summary_lines))
