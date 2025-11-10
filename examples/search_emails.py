"""
Example: search emails by subject pattern

Demonstrates how to search the inbox for messages whose subject matches
the provided pattern.
"""
from mail_parser.collector import MailCollector

try:
    from outlook_parser.utils.logger import log_message  # type: ignore
except ImportError:  # pragma: no cover
    from utils.logger import log_message  # type: ignore


def run():
    # TODO: replace with real credentials
    collector = MailCollector('your_email', 'your_password')

    # Search for subjects containing "report"
    emails = collector.search_emails(
        subject_pattern='report',
        folder='Inbox',
        days=30
    )

    log_message(f"🔍 Found emails with 'report' in subject: {len(emails)}")


if __name__ == '__main__':
    run()
