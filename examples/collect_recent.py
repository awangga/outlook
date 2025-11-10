"""
Example: collect emails from last N days

Collect emails from a given number of days (default in this example: 7)
and print a short summary. Replace credentials before running.
"""
from mail_parser.collector import MailCollector


def run():
    # TODO: replace with real credentials
    collector = MailCollector('your_email', 'your_password')

    # Emails from the last week
    emails = collector.get_emails_since(days=7, folder='Inbox')

    collector.print_summary(emails)


if __name__ == '__main__':
    run()
