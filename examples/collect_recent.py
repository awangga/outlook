"""
This script demonstrates how to collect emails from the last N days.

This example initializes a `MailCollector` instance, fetches all emails from the
'Inbox' folder that were received in the last 7 days, and then prints a summary
of the collected emails.
"""
from mail_parser.collector import MailCollector


def run():
    """
    Initializes the MailCollector, collects emails from the last 7 days,
    and prints a summary.
    """
    # TODO: Replace with your actual credentials
    collector = MailCollector('your_email', 'your_password')

    # Emails from the last week
    emails = collector.get_emails_since(days=7, folder='Inbox')

    collector.print_summary(emails)


if __name__ == '__main__':
    run()
