"""
This script demonstrates how to forward emails that match a specific condition
to another recipient.

This example initializes a `MailCollector` to search for emails with the word
"important" in the subject from the last 3 days. It then uses a `MailSender`
to forward each of the found emails to a specified recipient.
"""
from mail_parser.collector import MailCollector
from mail_parser.sender import MailSender


def run():
    """
    Initializes the MailCollector and MailSender, searches for emails with
    "important" in the subject, and forwards them.
    """
    # TODO: Replace with your actual credentials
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
