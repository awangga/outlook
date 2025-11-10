"""
Example: bulk send to multiple recipients

This example shows how to send the same message to multiple recipients using
the project's MailSender. Replace the placeholder credentials before running.
"""
from mail_parser.sender import MailSender

try:
    from outlook_parser.utils.logger import log_message  # type: ignore
except ImportError:  # pragma: no cover
    from utils.logger import log_message  # type: ignore


def run():
    # TODO: replace with real credentials
    sender = MailSender('your_email', 'your_password')

    recipients = [
        'user1@example.com',
        'user2@example.com',
        'user3@example.com'
    ]

    results = sender.send_bulk_emails(
        recipients=recipients,
        subject='Bulk mailing',
        body='This message is sent to all recipients'
    )

    # Check and log results
    for email, success in results.items():
        status = "✅" if success else "❌"
        log_message(f"{status} {email}")


if __name__ == '__main__':
    run()
