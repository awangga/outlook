"""
This script demonstrates how to search for emails by a subject pattern.

This example initializes a `MailCollector` instance and uses the `search_emails`
method to find all emails in the 'Inbox' folder from the last 30 days that
contain the word "report" in their subject.
"""
from mail_parser.collector import MailCollector


def run():
    """
    Initializes the MailCollector, searches for emails with "report" in the
    subject, and prints the number of emails found.
    """
    # TODO: Replace with your actual credentials
    collector = MailCollector('your_email', 'your_password')

    # Search for emails with "report" in the subject
    emails = collector.search_emails(
        subject_pattern='report',
        folder='Inbox',
        days=30
    )

    print(f"🔍 Found emails with 'report' in the subject: {len(emails)}")


if __name__ == '__main__':
    run()
