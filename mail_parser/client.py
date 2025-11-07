import email
import imaplib
import smtplib
import datetime
import email.mime.multipart
import config
import base64


class OutlookClient:
    """Low-level Outlook Web Access client wrapping IMAP/SMTP calls."""

    def __init__(self):
        pass
        # self.imap = imaplib.IMAP4_SSL('imap-mail.outlook.com')
        # self.smtp = smtplib.SMTP('smtp-mail.outlook.com')

    def login(self, username, password):
        self.username = username
        self.password = password
        login_attempts = 0
        max_attempts = 3
        while login_attempts < max_attempts:
            try:
                self.imap = imaplib.IMAP4_SSL(config.imap_server,config.imap_port)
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
        # self.login()
        return self.imap.list()

    def select(self, str):
        return self.imap.select(str)

    def inbox(self):
        return self.imap.select("Inbox")

    def junk(self):
        return self.imap.select("Junk")

    def logout(self):
        return self.imap.logout()

    def since_date(self, days):
        mydate = datetime.datetime.now() - datetime.timedelta(days=days)
        return mydate.strftime("%d-%b-%Y")

    def allIdsSince(self, days):
        r, d = self.imap.search(None, '(SINCE "'+self.since_date(days)+'")', 'ALL')
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

    def allIdsToday(self):
        return self.allIdsSince(1)

    def readIdsSince(self, days):
        r, d = self.imap.search(None, '(SINCE "'+self.date_since(days)+'")', 'SEEN')
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

    def readIdsToday(self):
        return self.readIdsSince(1)

    def unreadIdsSince(self, days):
        r, d = self.imap.search(None, '(SINCE "'+self.since_date(days)+'")', 'UNSEEN')
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

    def unreadIdsToday(self):
        return self.unreadIdsSince(1)

    def allIds(self):
        r, d = self.imap.search(None, "ALL")
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

    def readIds(self):
        r, d = self.imap.search(None, "SEEN")
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

    def unreadIds(self):
        r, d = self.imap.search(None, "UNSEEN")
        list = d[0].split(b' ')  # Python 3: split by bytes
        return list

    def hasUnread(self):
        list = self.unreadIds()
        # Python 3: compare with bytes
        return list != [b'']

    def getIdswithWord(self, ids, word):
        stack = []
        for id in ids:
            self.getEmail(id)
            if word in self.mailbody().lower():
                stack.append(id)
        return stack

    def getEmail(self, id):
        r, d = self.imap.fetch(id, "(RFC822)")
        self.raw_email = d[0][1]
        # Python 3: use message_from_bytes instead of message_from_string
        self.email_message = email.message_from_bytes(self.raw_email)
        return self.email_message

    def unread(self):
        list = self.unreadIds()
        latest_id = list[-1]
        return self.getEmail(latest_id)

    def read(self):
        list = self.readIds()
        latest_id = list[-1]
        return self.getEmail(latest_id)

    def readToday(self):
        list = self.readIdsToday()
        latest_id = list[-1]
        return self.getEmail(latest_id)

    def unreadToday(self):
        list = self.unreadIdsToday()
        latest_id = list[-1]
        return self.getEmail(latest_id)

    def readOnly(self, folder):
        return self.imap.select(folder, readonly=True)

    def writeEnable(self, folder):
        return self.imap.select(folder, readonly=False)

    def rawRead(self):
        list = self.readIds()
        latest_id = list[-1]
        r, d = self.imap.fetch(latest_id, "(RFC822)")
        self.raw_email = d[0][1]
        return self.raw_email

    def mailbody(self):
        """
        Извлекает и декодирует ТЕКСТОВОЕ тело письма (text/plain).
        НЕ возвращает HTML - только чистый текст!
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
        """
        Извлекает HTML-версию тела письма (text/html).
        Используется только если нужен HTML, а не текст.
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
        """Декодирует тему письма из MIME-encoded формата"""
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
        """Декодирует адрес отправителя из MIME-encoded формата"""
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
        """Декодирует адреса получателей из MIME-encoded формата"""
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
        return self.email_message['date']

    def mailreturnpath(self):
        return self.email_message['Return-Path']

    def mailreplyto(self):
        return self.email_message['Reply-To']

    def mailall(self):
        return self.email_message

    # DEPRECATED: mailbodydecoded() пытается декодировать base64 из обычного текста
    # и почти всегда вызывает исключение. Используйте mailbody() напрямую.
    # def mailbodydecoded(self):
    #     return base64.urlsafe_b64decode(self.mailbody())
