"""
Example: search emails by subject pattern
"""
from mail_parser.collector import MailCollector


def run():
    # TODO: заменить на реальные учётные данные
    collector = MailCollector('your_email', 'your_password')

    # Поиск писем с "отчет" в теме
    emails = collector.search_emails(
        subject_pattern='отчет',
        folder='Inbox',
        days=30
    )

    print(f"🔍 Найдено писем с 'отчет' в теме: {len(emails)}")


if __name__ == '__main__':
    run()
