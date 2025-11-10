"""
Example: collect unread emails and print some fields
"""
from mail_parser.collector import MailCollector

try:
    from outlook_parser.utils.logger import log_message  # type: ignore
except ImportError:  # pragma: no cover
    from utils.logger import log_message  # type: ignore


def run():
    # Instantiate the collector with your actual Outlook credentials.
    collector = MailCollector('your_email', 'your_password')

    # Fetch only unread emails from the Inbox to avoid revisiting processed messages.
    emails = collector.get_all_emails(folder='Inbox', only_unread=True)

    # Provide a quick summary of how many unread emails were collected.
    log_message(f"📬 Unread emails: {len(emails)}")

    # Walk through each unread email and display key headers for quick triage.
    for email in emails:
        log_message(f"From: {email['from']}")
        log_message(f"Subject: {email['subject']}")
        log_message("=" * 60)


if __name__ == '__main__':
    run()
