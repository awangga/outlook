"""
This script demonstrates how to collect the latest N emails from the Inbox,
save them to both JSON and CSV files, and print a summary of the collected emails.

This example initializes a `MailCollector` instance, fetches the last 50 emails
from the 'Inbox' folder, prints a summary of the collected emails, and then saves
them to `collected_emails.json` and `collected_emails.csv`.
"""
from mail_parser.collector import MailCollector


def run():
    """
    Initializes the MailCollector, collects the last 50 emails from the Inbox,
    prints a summary, and saves the emails to JSON and CSV files.
    """
    # TODO: Replace with your actual credentials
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
