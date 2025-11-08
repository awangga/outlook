"""
Example: collect emails from last N days
"""
from mail_parser.collector import MailCollector


def run():
    # TODO: заменить на реальные учётные данные
    collector = MailCollector('your_email', 'your_password')

    # Письма за неделю
    emails = collector.get_emails_since(days=7, folder='Inbox')

    collector.print_summary(emails)


if __name__ == '__main__':
    run()
