"""
Example: collect all emails from Inbox (last N)
Save JSON/CSV and print summary.
"""
from mail_parser.collector import MailCollector


def run():
    # TODO: заменить на реальные учётные данные
    collector = MailCollector('your_email', 'your_password')

    # Собираем последние 50 писем
    emails = collector.get_all_emails(folder='Inbox', limit=50)

    # Выводим сводку
    collector.print_summary(emails)

    # Сохраняем в JSON
    collector.save_to_json(emails, 'collected_emails.json')

    # Сохраняем в CSV
    collector.save_to_csv(emails, 'collected_emails.csv')


if __name__ == '__main__':
    run()
