import email
import imaplib
import smtplib
import datetime
import email.mime.multipart
import email.mime.text
from email.message import EmailMessage
from contextlib import contextmanager
import base64
try:  # Prefer absolute import when available (installed package scenario)
    from outlook_parser import config  # type: ignore
    from mail_parser.utils.logger import get_logger  # type: ignore
except ImportError:  # pragma: no cover - fallback for local execution/tests
    import config  # type: ignore
    try:
        from mail_parser.utils.logger import get_logger  # type: ignore
    except ImportError:
        from utils.logger import get_logger  # type: ignore


logger = get_logger(__name__)


class OutlookClient:
    """A low-level client for interacting with Outlook accounts via IMAP and SMTP.

    This class provides methods to connect to an Outlook account, send and receive
    emails, and manage mailboxes. It encapsulates the complexities of the IMAP and
    SMTP protocols, offering a simplified interface for common email operations.
    """

    def __init__(self):
        """Initializes the OutlookClient.

        This constructor initializes the client but does not establish any network
        connections. The login method must be called to connect and authenticate.
        """
        pass
        # self.imap = imaplib.IMAP4_SSL('imap-mail.outlook.com')
        # self.smtp = smtplib.SMTP('smtp-mail.outlook.com')

    @contextmanager
    def _smtp_connection(self):
        smtp = smtplib.SMTP(config.smtp_server, config.smtp_port)
        try:
            smtp.ehlo()
            smtp.starttls()
            smtp.login(self.username, self.password)
            yield smtp
        finally:
            try:
                smtp.quit()
            except Exception:
                logger.debug("SMTP quit failed", exc_info=True)

    def _ensure_ok(self, status, command, response=None, allowed_statuses=(
        'OK',
    )):
        if status not in allowed_statuses:
            raise RuntimeError(f"{command} failed: {status} {response or ''}")

    def _parse_id_list(self, data):
        if not data:
            return []
        raw = data[0]
        if not raw:
            return []
        return [item for item in raw.split() if item]

    def _normalize_uid(self, uid):
        if isinstance(uid, bytes):
            return uid
        return str(uid).encode('utf-8')

    def _search_uids(self, *criteria):
        if not criteria:
            criteria = ('ALL',)
        status, data = self.imap.uid('SEARCH', None, *criteria)
        self._ensure_ok(status, 'UID SEARCH', data)
        return self._parse_id_list(data)

    def _fetch_email_by_uid(self, uid):
        uid_bytes = self._normalize_uid(uid)
        status, data = self.imap.uid('FETCH', uid_bytes, '(RFC822)')
        self._ensure_ok(status, 'UID FETCH', data)
        if not data or not isinstance(data[0], tuple):
            raise RuntimeError('Empty FETCH response')
        return data[0][1]

    def login(self, username, password):
        """Logs into the Outlook account using IMAP.

        Args:
            username (str): The email address to log in with.
            password (str): The password for the email account.

        Raises:
            RuntimeError: If the login fails after multiple attempts.
        """
        self.username = username
        self.password = password
        login_attempts = 0
        max_attempts = 3
        while login_attempts < max_attempts:
            try:
                self.imap = imaplib.IMAP4_SSL(config.imap_server, config.imap_port)
                r, d = self.imap.login(username, password)
                self._ensure_ok(r, 'IMAP LOGIN', d)
                logger.info("Signed in as %s %s", self.username, d)
                return
            except Exception as err:
                logger.warning("Sign in error: %s", err)
                login_attempts = login_attempts + 1
                if login_attempts < max_attempts:
                    continue
                # No longer rely on assert; raise a real exception instead.
                raise RuntimeError(f'Login failed after {max_attempts} attempts') from err

    def sendEmailMIME(self, recipient, subject, message):
        """Sends an email using MIME multipart format.

        Args:
            recipient (str): The recipient's email address.
            subject (str): The subject of the email.
            message (str): The body of the email. This is not currently used.
        """
        msg = email.mime.multipart.MIMEMultipart()
        msg['to'] = recipient
        msg['from'] = self.username
        msg['subject'] = subject
        msg.add_header('reply-to', self.username)
        msg.attach(email.mime.text.MIMEText(message or '', 'html', 'utf-8'))

        try:
            with self._smtp_connection() as smtp:
                smtp.sendmail(msg['from'], [msg['to']], msg.as_string())
            logger.info("Email replied to %s", recipient)
        except smtplib.SMTPException:
            logger.exception("Unable to send email to %s via MIME", recipient)

    def sendEmail(self, recipient, subject, message):
        """Sends a plain text email.

        Args:
            recipient (str): The recipient's email address.
            subject (str): The subject of the email.
            message (str): The HTML content of the email body.

        Raises:
            Exception: If sending the email fails after multiple attempts.
        """
        message = message or ''
        msg = EmailMessage()
        msg['From'] = self.username
        msg['To'] = recipient
        msg['Subject'] = subject
        msg['Reply-To'] = self.username
        msg.set_content('This message contains HTML content. Please view it in an HTML-capable client.')
        msg.add_alternative(message, subtype='html')
        attempts = 0
        while True:
            try:
                with self._smtp_connection() as smtp:
                    smtp.send_message(msg)
                logger.info("Email sent to %s", recipient)
                return
            except Exception as err:
                logger.warning("Sending email to %s failed: %s", recipient, err)
                attempts = attempts + 1
                if attempts < 3:
                    continue
                raise Exception("Send failed. Check the recipient email address")

    def list(self):
        """Lists all mailboxes.

        Returns:
            tuple: A tuple containing the server response and a list of mailboxes.
        """
        status, data = self.imap.list()
        self._ensure_ok(status, 'LIST', data)
        return data

    def select(self, str):
        """Selects a mailbox.

        Args:
            str (str): The name of the mailbox to select.

        Returns:
            tuple: A tuple containing the server response and data.
        """
        status, data = self.imap.select(str)
        self._ensure_ok(status, f'SELECT {str}', data)
        return data

    def inbox(self):
        """Selects the Inbox mailbox.

        Returns:
            tuple: The result of the select command for the "Inbox" mailbox.
        """
        return self.select("Inbox")

    def junk(self):
        """Selects the Junk mailbox.

        Returns:
            tuple: The result of the select command for the "Junk" mailbox.
        """
        return self.select("Junk")

    def logout(self):
        """Logs out from the IMAP server.

        Returns:
            tuple: The server's response to the logout command.
        """
        status, data = self.imap.logout()
        self._ensure_ok(status, 'LOGOUT', data, allowed_statuses=('BYE', 'OK'))
        return data

    def since_date(self, days):
        """Calculates the date 'days' ago from now.

        Args:
            days (int): The number of days to go back.

        Returns:
            str: The formatted date string (e.g., "01-Jan-2023").
        """
        mydate = datetime.datetime.now() - datetime.timedelta(days=days)
        return mydate.strftime("%d-%b-%Y")

    def allIdsSince(self, days):
        """Retrieves all email IDs since a specified number of days.

        Args:
            days (int): The number of days back from which to retrieve email IDs.

        Returns:
            list: A list of email IDs as bytes.
        """
        return self._search_uids('SINCE', self.since_date(days))

    def allIdsToday(self):
        """Retrieves all email IDs from today.

        Returns:
            list: A list of email IDs as bytes from the current day.
        """
        return self.allIdsSince(1)

    def readIdsSince(self, days):
        """Retrieves IDs of read emails since a specified number of days.

        Args:
            days (int): The number of days back.

        Returns:
            list: A list of read email IDs as bytes.
        """
        return self._search_uids('SINCE', self.since_date(days), 'SEEN')

    def readIdsToday(self):
        """Retrieves IDs of read emails from today.

        Returns:
            list: A list of read email IDs as bytes from today.
        """
        return self.readIdsSince(1)

    def unreadIdsSince(self, days):
        """Retrieves IDs of unread emails since a specified number of days.

        Args:
            days (int): The number of days back.

        Returns:
            list: A list of unread email IDs as bytes.
        """
        return self._search_uids('SINCE', self.since_date(days), 'UNSEEN')

    def unreadIdsToday(self):
        """Retrieves IDs of unread emails from today.

        Returns:
            list: A list of unread email IDs as bytes from today.
        """
        return self.unreadIdsSince(1)

    def allIds(self):
        """Retrieves all email IDs in the currently selected mailbox.

        Returns:
            list: A list of all email IDs as bytes.
        """
        return self._search_uids('ALL')

    def searchIds(self, *criteria):
        """Runs an arbitrary UID SEARCH with given criteria."""
        return self._search_uids(*criteria)

    def readIds(self):
        """Retrieves all read email IDs in the currently selected mailbox.

        Returns:
            list: A list of read email IDs as bytes.
        """
        return self._search_uids('SEEN')

    def unreadIds(self):
        """Retrieves all unread email IDs in the currently selected mailbox.

        Returns:
            list: A list of unread email IDs as bytes.
        """
        return self._search_uids('UNSEEN')

    def hasUnread(self):
        """Checks if there are any unread emails.

        Returns:
            bool: True if there are unread emails, False otherwise.
        """
        return bool(self.unreadIds())

    def getIdswithWord(self, ids, word):
        """Filters email IDs by a word present in the email body.

        Args:
            ids (list): A list of email IDs to search through.
            word (str): The word to search for in the email body (case-insensitive).

        Returns:
            list: A list of email IDs that contain the specified word in their body.
        """
        # Normalize the search word once for case-insensitive matching
        needle = word.lower()
        stack = []
        for id in ids:
            self.getEmail(id)
            if needle in self.mailbody().lower():
                stack.append(id)
        return stack

    def getEmail(self, id):
        """Fetches a specific email by its ID.

        Args:
            id (bytes): The ID of the email to fetch.

        Returns:
            email.message.Message: An email message object.
        """
        uid_bytes = self._normalize_uid(id)
        self.raw_email = self._fetch_email_by_uid(uid_bytes)
        # Python 3: use message_from_bytes instead of message_from_string
        self.email_message = email.message_from_bytes(self.raw_email)
        self.last_uid = uid_bytes
        return self.email_message

    def unread(self):
        """Fetches the latest unread email.

        Returns:
            email.message.Message: The latest unread email message object.
        """
        ids = self.unreadIds()
        if not ids:
            return None
        latest_id = ids[-1]
        return self.getEmail(latest_id)

    def read(self):
        """Fetches the latest read email.

        Returns:
            email.message.Message: The latest read email message object.
        """
        ids = self.readIds()
        if not ids:
            return None
        latest_id = ids[-1]
        return self.getEmail(latest_id)

    def readToday(self):
        """Fetches the latest read email from today.

        Returns:
            email.message.Message: The latest read email message object from today.
        """
        ids = self.readIdsToday()
        if not ids:
            return None
        latest_id = ids[-1]
        return self.getEmail(latest_id)

    def unreadToday(self):
        """Fetches the latest unread email from today.

        Returns:
            email.message.Message: The latest unread email message object from today.
        """
        ids = self.unreadIdsToday()
        if not ids:
            return None
        latest_id = ids[-1]
        return self.getEmail(latest_id)

    def readOnly(self, folder):
        """Selects a mailbox in read-only mode.

        Args:
            folder (str): The name of the folder to select.

        Returns:
            tuple: The server's response.
        """
        status, data = self.imap.select(folder, readonly=True)
        self._ensure_ok(status, f'SELECT {folder} READONLY', data)
        return data

    def writeEnable(self, folder):
        """Selects a mailbox in read-write mode.

        Args:
            folder (str): The name of the folder to select.

        Returns:
            tuple: The server's response.
        """
        status, data = self.imap.select(folder, readonly=False)
        self._ensure_ok(status, f'SELECT {folder} READWRITE', data)
        return data

    def rawRead(self):
        """Fetches the raw content of the latest read email.

        Returns:
            bytes: The raw email content.
        """
        ids = self.readIds()
        if not ids:
            return b''
        latest_id = ids[-1]
        raw = self._fetch_email_by_uid(latest_id)
        self.raw_email = raw
        return raw

    def mailbody(self):
        """Extracts and decodes the plain text body of an email.

        This method prioritizes 'text/plain' parts of a multipart email and
        ignores attachments and inline images.

        Returns:
            str: The decoded plain text body of the email. If no plain text
                 part is found, it returns an empty string.
        """
        if self.email_message.is_multipart():
            # For multipart messages gather ONLY text/plain parts.
            plain_parts = []
            for part in self.email_message.walk():
                content_type = part.get_content_type()
                content_disposition = str(part.get("Content-Disposition", ""))
                
                # Skip attachments (attachment and inline dispositions).
                if "attachment" in content_disposition.lower() or "inline" in content_disposition.lower():
                    continue
                
                # Extra guard: any part with filename should be treated as an attachment.
                if part.get_filename():
                    continue
                    
                # Capture ONLY text/plain segments (ignore text/html).
                if content_type == "text/plain":
                    try:
                        payload = part.get_payload(decode=True)
                        if isinstance(payload, bytes):
                            # Use declared charset or default to utf-8
                            charset = part.get_content_charset() or 'utf-8'
                            plain_parts.append(payload.decode(charset, errors='ignore'))
                        else:
                            plain_parts.append(str(payload))
                    except:
                        plain_parts.append(str(part.get_payload()))
            
            return '\n\n'.join(plain_parts) if plain_parts else ''
        else:
            # For single-part messages, inspect the payload directly.
            content_type = self.email_message.get_content_type()
            # If the content is HTML, return an empty string rather than converting it.
            if content_type == "text/html":
                return ''
            
            try:
                payload = self.email_message.get_payload(decode=True)
                if isinstance(payload, bytes):
                    # Use declared charset or default to utf-8
                    charset = self.email_message.get_content_charset() or 'utf-8'
                    return payload.decode(charset, errors='ignore')
                return str(payload)
            except:
                return str(self.email_message.get_payload())

    def mailbody_html(self):
        """Extracts the HTML body of an email.

        This method searches for 'text/html' parts in a multipart email.

        Returns:
            str: The HTML body of the email as a string. Returns an empty string
                 if no HTML part is found.
        """
        if self.email_message.is_multipart():
            # Collect ONLY text/html parts.
            html_parts = []
            for part in self.email_message.walk():
                content_type = part.get_content_type()
                content_disposition = str(part.get("Content-Disposition", ""))
                
                # Skip attachments entirely.
                if "attachment" in content_disposition.lower() or "inline" in content_disposition.lower():
                    continue
                if part.get_filename():
                    continue
                    
                # Collect ONLY text/html segments.
                if content_type == "text/html":
                    try:
                        payload = part.get_payload(decode=True)
                        if isinstance(payload, bytes):
                            # Use declared charset or default to utf-8
                            charset = part.get_content_charset() or 'utf-8'
                            html_parts.append(payload.decode(charset, errors='ignore'))
                        else:
                            html_parts.append(str(payload))
                    except:
                        html_parts.append(str(part.get_payload()))
            
            return '\n\n'.join(html_parts) if html_parts else ''
        else:
            # For simple single-part messages.
            content_type = self.email_message.get_content_type()
            if content_type != "text/html":
                return ''
            
            try:
                payload = self.email_message.get_payload(decode=True)
                if isinstance(payload, bytes):
                    # Use declared charset or default to utf-8
                    charset = self.email_message.get_content_charset() or 'utf-8'
                    return payload.decode(charset, errors='ignore')
                return str(payload)
            except:
                return str(self.email_message.get_payload())

    def mailbody_extracted(self, **kwargs):
        """Extracts clean text from HTML email body using HTMLExtractor.
        
        This method extracts the HTML body and then uses HTMLExtractor to get
        clean, readable text with email-specific optimizations (removes tracking
        pixels, hidden elements, preserves list structure).
        
        Args:
            **kwargs: Additional arguments passed to HTMLExtractor config:
                - remove_hidden_elements: bool (default: True)
                - remove_tracking_pixels: bool (default: True)
                - preserve_list_structure: bool (default: True)
                - collapse_whitespace: bool (default: True)
        
        Returns:
            str: Clean extracted text from HTML body. Falls back to plain text
                 body if no HTML is found.
        """
        try:
            from mail_parser.email.html_extractor import extract_text_from_html
        except ImportError as e:
            logger.warning(f"HTMLExtractor not available: {e}, falling back to plain text")
            return self.mailbody()
        
        html_body = self.mailbody_html()
        if html_body:
            try:
                return extract_text_from_html(html_body, **kwargs)
            except Exception as e:
                logger.warning(f"Failed to extract text from HTML: {e}, falling back to plain text")
                return self.mailbody()
        
        # Fallback to plain text if no HTML
        return self.mailbody()

    def mailsubject(self):
        """Decodes the email subject from MIME-encoded format.

        Returns:
            str: The decoded subject line.
        """
        from email.header import decode_header
        subject = self.email_message['Subject']
        if subject:
            decoded_parts = decode_header(subject)
            subject_str = ''
            for content, encoding in decoded_parts:
                if isinstance(content, bytes):
                    subject_str += content.decode(encoding or 'utf-8', errors='ignore')
                else:
                    subject_str += content
            return subject_str
        return ''

    def mailfrom(self):
        """Decodes the sender's address from MIME-encoded format.

        Returns:
            str: The decoded sender's email address.
        """
        from email.header import decode_header
        from_header = self.email_message['from']
        if from_header:
            decoded_parts = decode_header(from_header)
            from_str = ''
            for content, encoding in decoded_parts:
                if isinstance(content, bytes):
                    from_str += content.decode(encoding or 'utf-8', errors='ignore')
                else:
                    from_str += content
            return from_str
        return ''

    def mailto(self):
        """Decodes the recipient's address from MIME-encoded format.

        Returns:
            str: The decoded recipient's email address.
        """
        from email.header import decode_header
        to_header = self.email_message['to']
        if to_header:
            decoded_parts = decode_header(to_header)
            to_str = ''
            for content, encoding in decoded_parts:
                if isinstance(content, bytes):
                    to_str += content.decode(encoding or 'utf-8', errors='ignore')
                else:
                    to_str += content
            return to_str
        return ''

    def maildate(self):
        """Retrieves the date of the email.

        Returns:
            str: The date from the email headers.
        """
        return self.email_message['date']

    def mailreturnpath(self):
        """Retrieves the return path of the email.

        Returns:
            str: The return path from the email headers.
        """
        return self.email_message['Return-Path']

    def mailreplyto(self):
        """Retrieves the reply-to address of the email.

        Returns:
            str: The reply-to address from the email headers.
        """
        return self.email_message['Reply-To']

    def mailall(self):
        """Retrieubs the entire email message object.

        Returns:
            email.message.Message: The complete email message object.
        """
        return self.email_message

    # DEPRECATED: mailbodydecoded() tries to base64-decode regular text
    # and almost always raises an exception. Use mailbody() directly instead.
    # def mailbodydecoded(self):
    #     return base64.urlsafe_b64decode(self.mailbody())
