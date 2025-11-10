"""
Example: combined workflow — collect stats and send an HTML report

This example collects simple statistics for recent emails and sends an
HTML report by email. Replace placeholders with real credentials and
recipients before use.
"""
from mail_parser.collector import MailCollector
from mail_parser.sender import MailSender
from datetime import datetime
from outlook_parser.logger import logger


def run():
    # TODO: replace with real credentials
    collector = MailCollector('your_email', 'your_password')

    all_emails = collector.get_emails_since(days=1, folder='Inbox')
    unread_emails = collector.get_emails_since(days=1, folder='Inbox', only_unread=True)

    report = f"""
    <h2>Daily mail report</h2>
    <p>Date: {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>

    <h3>Statistics:</h3>
    <ul>
        <li>Total emails (24h): {len(all_emails)}</li>
        <li>Unread: {len(unread_emails)}</li>
    </ul>

    <h3>Latest unread:</h3>
    <ol>
    """

    for email in unread_emails[:10]:  # first 10
        report += f"""
        <li>
            <strong>{email['subject']}</strong><br>
            From: {email['from']}<br>
            Date: {email['date']}
        </li>
        """

    report += "</ol>"

    # TODO: replace with real credentials
    sender = MailSender('your_email', 'your_password')
    sender.send_email(
        to='myemail@example.com',
        subject=f'Mail report {datetime.now().strftime("%Y-%m-%d")}',
        body=report,
        html=True
    )

    logger.info("✅ Report sent")


if __name__ == '__main__':
    run()
