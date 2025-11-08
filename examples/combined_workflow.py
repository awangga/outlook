"""
This script demonstrates a combined workflow of collecting email statistics and
sending an HTML report.

This example initializes a `MailCollector` to fetch all and unread emails from
the last day. It then constructs an HTML report with these statistics and sends
it to a specified recipient using the `MailSender`.
"""
from mail_parser.collector import MailCollector
from mail_parser.sender import MailSender
from datetime import datetime
import logging

logger = logging.getLogger(__name__)


def run():
    """
    Initializes the MailCollector and MailSender, collects email statistics,
    constructs an HTML report, and sends it.
    """
    # TODO: Replace with your actual credentials
    collector = MailCollector('your_email', 'your_password')

    all_emails = collector.get_emails_since(days=1, folder='Inbox')
    unread_emails = collector.get_emails_since(days=1, folder='Inbox', only_unread=True)
    # TODO: Replace with your actual credentials
    report = f"""
    <h2>Daily Email Report</h2>
    <p>Date: {datetime.now().strftime('%d.%m.%Y %H:%M')}</p>

    <h3>Statistics:</h3>
    <ul>
        <li>Total emails in the last 24 hours: {len(all_emails)}</li>
        <li>Unread: {len(unread_emails)}</li>
    </ul>

    <h3>Recent Unread Emails:</h3>
    <ol>
    """

    for email in unread_emails[:10]:  # First 10
        report += f"""
        <li>
            <strong>{email['subject']}</strong><br>
            From: {email['from']}<br>
            Date: {email['date']}
        </li>
        """

    report += "</ol>"

    # TODO: Replace with your actual credentials
    sender = MailSender('your_email', 'your_password')
    sender.send_email(
        to='myemail@example.com',
        subject=f'Email Report {datetime.now().strftime("%d.%m.%Y")}',
        body=report,
        html=True
    )

    logger.info("✅ Report sent")


if __name__ == '__main__':
    run()
