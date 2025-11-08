import email
import imaplib
import smtplib
import datetime
import email.mime.multipart
import config
import base64


class OutlookClient:
    """A low-level client for interacting with Outlook accounts via IMAP and SMTP.

    This class provides methods to connect to an Outlook account, send and receive
    emails, and manage mailboxes. It encapsulates the complexities of the IMAP and
    SMTP protocols, offering a simplified interface for common email operations.

    Attributes:
        username (str): The email address used for authentication.
        password (str): The password for the email account.
        imap (imaplib.IMAP4_SSL): The IMAP client instance.
        smtp (smtplib.SMTP): The SMTP client instance.
        raw_email (bytes): The raw content of the last fetched email.
        email_message (email.message.Message): The parsed email message object.
    """

    def __init__(self):
        """Initializes the OutlookClient.

        This constructor initializes the client but does not establish any network
        connections. The login method must be called to connect and authenticate.
        """
        pass
        # self.imap = imaplib.IMAP4_SSL('imap-mail.outlook.com')
        # self.smtp = smtplib.SMTP('smtp-mail.outlook.com')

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
                if r != 'OK':
                    raise RuntimeError(f'login failed: {r}')
                print(" > Signed in as %s" % self.username, d)
                return
            except Exception as err:
                print(" > Sign in error: %s" % str(err))
                login_attempts = login_attempts + 1
                if login_attempts < max_attempts:
                    continue
                # Больше не используем assert - выбрасываем реальное исключение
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
        # headers = "\r\n".join(["from: " + "sms@kitaklik.com","subject: " + subject,"to: " + recipient,"mime-version: 1.0","content-type: text/html"])
        # content = headers + "\r\n\r\n" + message
        try:
            self.smtp = smtplib.SMTP(config.smtp_server, config.smtp_port)
            self.smtp.ehlo()
            self.smtp.starttls()
            self.smtp.login(self.username, self.password)
            self.smtp.sendmail(msg['from'], [msg['to']], msg.as_string())
            print("   email replied")
        except smtplib.SMTPException:
            print("Error: unable to send email")

    def sendEmail(self, recipient, subject, message):
        """Sends a plain text email.

        Args:
            recipient (str): The recipient's email address.
            subject (str): The subject of the email.
            message (str): The HTML content of the email body.

        Raises:
            Exception: If sending the email fails after multiple attempts.
        """
        headers = "\r\n".join([
            "from: " + self.username,
            "subject: " + subject,
            "to: " + recipient,
            "mime-version: 1.0",
            "content-type: text/html"
        ])
        content = headers + "\r\n\r\n" + message
        attempts = 0
        while True:
            try:
                self.smtp = smtplib.SMTP(config.smtp_server, config.smtp_port)
                self.smtp.ehlo()
                self.smtp.starttls()
                self.smtp.login(self.username, self.password)
                self.smtp.sendmail(self.username, recipient, content)
                print("   email sent.")
                return
            except Exception as err:
                print("   Sending email failed: %s" % str(err))
                attempts = attempts + 1
                if attempts < 3:
                    continue
                raise Exception("Send failed. Check the recipient email address")

    def list(self):
        """Lists all mailboxes.

        Returns:
            tuple: A tuple containing the server response and a list of mailboxes.
        """
        # self.login()
        return self.imap.list()

    def select(self, str):
        """Selects a mailbox.

        Args:
            str (str): The name of the mailbox to select.

        Returns:
            tuple: A tuple containing the server response and data.
        """
        return self.imap.select(str)

    def inbox(self):
        """Selects the Inbox mailbox.

        Returns:
            tuple: The result of the select command for the "Inbox" mailbox.
        """
        return self.imap.select("Inbox")

    def junk(self):
        """Selects the Junk mailbox.

        Returns:
            tuple: The result of the select command for the "Junk" mailbox.
        """
        return self.imap.select("Junk")

    def logout(self):
        """Logs out from the IMAP server.

        Returns:
            tuple: The server's response to the logout command.
        """
        return self.imap.logout()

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
        r, d = self.imap.search(None, '(SINCE "' + self.since_date(days) + '")', 'ALL')
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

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
        r, d = self.imap.search(None, '(SINCE "' + self.since_date(days) + '")', 'SEEN')
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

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
        r, d = self.imap.search(None, '(SINCE "' + self.since_date(days) + '")', 'UNSEEN')
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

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
        r, d = self.imap.search(None, "ALL")
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

    def readIds(self):
        """Retrieves all read email IDs in the currently selected mailbox.

        Returns:
            list: A list of read email IDs as bytes.
        """
        r, d = self.imap.search(None, "SEEN")
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

    def unreadIds(self):
        """Retrieves all unread email IDs in the currently selected mailbox.

        Returns:
            list: A list of unread email IDs as bytes.
        """
        r, d = self.imap.search(None, "UNSEEN")
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

    def hasUnread(self):
        """Checks if there are any unread emails.

        Returns:
            bool: True if there are unread emails, False otherwise.
        """
        list = self.unreadIds()
        # Python 3: compare with bytes
        return list != [b'']

    def getIdswithWord(self, ids, word):
        """Filters email IDs by a word present in the email body.

        Args:
            ids (list): A list of email IDs to search through.
            word (str): The word to search for in the email body.

        Returns:
            list: A list of email IDs that contain the specified word in their body.
        """
        stack = []
        for id in ids:
            self.getEmail(id)
            if word in self.mailbody().lower():
                stack.append(id)
        return stack

    def getEmail(self, id):
        """Fetches a specific email by its ID.

        Args:
            id (bytes): The ID of the email to fetch.

        Returns:
            email.message.Message: An email message object.
        """
        r, d = self.imap.fetch(id, "(RFC822)")
        self.raw_email = d[0][1]
        # Python 3: use message_from_bytes instead of message_from_string
        self.email_message = email.message_from_bytes(self.raw_email)
        return self.email_message

    def unread(self):
        """Fetches the latest unread email.

        Returns:
            email.message.Message: The latest unread email message object.
        """
        list = self.unreadIds()
        latest_id = list[-1]
        return self.getEmail(latest_id)

    def read(self):
        """Fetches the latest read email.

        Returns:
            email.message.Message: The latest read email message object.
        """
        list = self.readIds()
        latest_id = list[-1]
        return self.getEmail(latest_id)

    def readToday(self):
        """Fetches the latest read email from today.

        Returns:
            email.message.Message: The latest read email message object from today.
        """
        list = self.readIdsToday()
        latest_id = list[-1]
        return self.getEmail(latest_id)

    def unreadToday(self):
        """Fetches the latest unread email from today.

        Returns:
            email.message.Message: The latest unread email message object from today.
        """
        list = self.unreadIdsToday()
        latest_id = list[-1]
        return self.getEmail(latest_id)

    def readOnly(self, folder):
        """Selects a mailbox in read-only mode.

        Args:
            folder (str): The name of the folder to select.

        Returns:
            tuple: The server's response.
        """
        return self.imap.select(folder, readonly=True)

    def writeEnable(self, folder):
        """Selects a mailbox in read-write mode.

        Args:
            folder (str): The name of the folder to select.

        Returns:
            tuple: The server's response.
        """
        return self.imap.select(folder, readonly=False)

    def rawRead(self):
        """Fetches the raw content of the latest read email.

        Returns:
            bytes: The raw email content.
        """
        list = self.readIds()
        latest_id = list[-1]
        r, d = self.imap.fetch(latest_id, "(RFC822)")
        self.raw_email = d[0][1]
        return self.raw_email

    def mailbody(self):
        """Extracts and decodes the plain text body of an email.

        This method prioritizes 'text/plain' parts of a multipart email and
        ignores attachments and inline images.

        Returns:
            str: The decoded plain text body of the email. If no plain text
                 part is found, it returns an empty string.
        """
        if self.email_message.is_multipart():
            # Для multipart сообщений собираем ТОЛЬКО text/plain части
            plain_parts = []
            for part in self.email_message.walk():
                content_type = part.get_content_type()
                content_disposition = str(part.get("Content-Disposition", ""))

                # Пропускаем вложения (attachment и inline)
                if "attachment" in content_disposition.lower() or "inline" in content_disposition.lower():
                    continue

                # Дополнительная проверка: если есть filename, это вложение
                if part.get_filename():
                    continue

                # Получаем ТОЛЬКО text/plain (игнорируем text/html)
                if content_type == "text/plain":
                    try:
                        plain_parts.append(part.get_payload(decode=True).decode('utf-8', errors='ignore'))
                    except:
                        plain_parts.append(str(part.get_payload()))

            return '\n\n'.join(plain_parts) if plain_parts else ''
        else:
            # Для простых сообщений
            content_type = self.email_message.get_content_type()
            # Если это HTML-письмо, возвращаем пустую строку (не конвертируем)
            if content_type == "text/html":
                return ''

            try:
                payload = self.email_message.get_payload(decode=True)
                if isinstance(payload, bytes):
                    return payload.decode('utf-8', errors='ignore')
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
            # Собираем ТОЛЬКО text/html части
            html_parts = []
            for part in self.email_message.walk():
                content_type = part.get_content_type()
                content_disposition = str(part.get("Content-Disposition", ""))

                # Пропускаем вложения
                if "attachment" in content_disposition.lower() or "inline" in content_disposition.lower():
                    continue
                if part.get_filename():
                    continue

                # Получаем ТОЛЬКО text/html
                if content_type == "text/html":
                    try:
                        html_parts.append(part.get_payload(decode=True).decode('utf-8', errors='ignore'))
                    except:
                        html_parts.append(str(part.get_payload()))

            return '\n\n'.join(html_parts) if html_parts else ''
        else:
            # Для простых сообщений
            content_type = self.email_message.get_content_type()
            if content_type != "text/html":
                return ''

            try:
                payload = self.email_message.get_payload(decode=True)
                if isinstance(payload, bytes):
                    return payload.decode('utf-8', errors='ignore')
                return str(payload)
            except:
                return str(self.email_message.get_payload())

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
        """Retrieves the entire email message object.

        Returns:
            email.message.Message: The complete email message object.
        """
        return self.email_message

    # DEPRECATED: mailbodydecoded() пытается декодировать base64 из обычного текста
    # и почти всегда вызывает исключение. Используйте mailbody() напрямую.
    # def mailbodydecoded(self):
    #     return base64.urlsafe_b64decode(self.mailbody())
