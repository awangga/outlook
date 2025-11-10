"""
Example: forward matching emails to another recipient

Searches for recent emails that match a subject pattern and forwards them
to a specified recipient. Replace credentials and recipient address before
using in production.
"""
from mail_parser.collector import MailCollector
from mail_parser.sender import MailSender


def run():
    # TODO: replace with real credentials
    collector = MailCollector('your_email', 'your_password')
    emails = collector.search_emails(subject_pattern='important', days=3)

    sender = MailSender('your_email', 'your_password')

    for email in emails:
        sender.forward_email(
            original_email=email,
            to='boss@example.com'
        )


if __name__ == '__main__':
    run()
