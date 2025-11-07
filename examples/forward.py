"""
Example: forward matching emails to another recipient
"""
from mail_parser.collector import MailCollector
from mail_parser.sender import MailSender


def run():
    # TODO: заменить на реальные учётные данные
    collector = MailCollector('your_email', 'your_password')
    emails = collector.search_emails(subject_pattern='важно', days=3)

    sender = MailSender('your_email', 'your_password')

    for email in emails:
        sender.forward_email(
            original_email=email,
            to='boss@example.com'
        )


if __name__ == '__main__':
    run()
