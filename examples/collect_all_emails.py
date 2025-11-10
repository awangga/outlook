"""
Example: collect all emails from Inbox (last N)

This script demonstrates collecting recent emails, printing a summary, and
saving results to JSON and CSV files. Replace the placeholder credentials
before running.
"""
from mail_parser.collector import MailCollector


def run():
    # TODO: replace with real credentials
    collector = MailCollector('your_email', 'your_password')

    # Collect the last 50 emails
    emails = collector.get_all_emails(folder='Inbox', limit=50)

    # Print a summary
    collector.print_summary(emails)

    # Save to JSON
    collector.save_to_json(emails, 'collected_emails.json')

    # Save to CSV
    collector.save_to_csv(emails, 'collected_emails.csv')


if __name__ == '__main__':
    run()
