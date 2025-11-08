"""
This script demonstrates how to send the same email to multiple recipients.

This example initializes a `MailSender` instance, defines a list of recipients, and
then calls the `send_bulk_emails` method to send the email to all of them.
Finally, it prints the status of each email sent.
"""
from mail_parser.sender import MailSender


def run():
    """
    Initializes the MailSender, sends an email to multiple recipients,
    and prints the results.
    """
    # TODO: Replace with your actual credentials
    sender = MailSender('your_email', 'your_password')

    recipients = [
        'user1@example.com',
        'user2@example.com',
        'user3@example.com'
    ]

    results = sender.send_bulk_emails(
        recipients=recipients,
        subject='Bulk Email',
        body='This email was sent to all recipients'
    )

    # Check the results
    for email, success in results.items():
        status = "✅" if success else "❌"
        print(f"{status} {email}")


if __name__ == '__main__':
    run()
