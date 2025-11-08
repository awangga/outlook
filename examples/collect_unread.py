"""
This script demonstrates how to collect unread emails and print some of their fields.

This example initializes a `MailCollector` instance, fetches all unread emails
from the 'Inbox' folder, and then prints the sender and subject of each unread email.
"""
from mail_parser.collector import MailCollector


def run():
    """
    Initializes the MailCollector, collects unread emails, and prints a summary.
    """
    # TODO: Replace with your actual credentials
    collector = MailCollector('your_email', 'your_password')

    # Only unread emails
    emails = collector.get_all_emails(folder='Inbox', only_unread=True)

    print(f"\n📬 Unread emails: {len(emails)}\n")

    for email in emails:
        print(f"From: {email['from']}")
        print(f"Subject: {email['subject']}")
        print(f"{'='*60}\n")


if __name__ == '__main__':
    run()
