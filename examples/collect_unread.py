"""
Example: collect unread emails and print some fields
"""
from mail_parser.collector import MailCollector


def run():
    # TODO: заменить на реальные учётные данные
    collector = MailCollector('your_email', 'your_password')

    # Только непрочитанные
    emails = collector.get_all_emails(folder='Inbox', only_unread=True)

    print(f"\n📬 Непрочитанных писем: {len(emails)}\n")

    for email in emails:
        print(f"От: {email['from']}")
        print(f"Тема: {email['subject']}")
        print(f"{'='*60}\n")


if __name__ == '__main__':
    run()
