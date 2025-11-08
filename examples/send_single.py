"""
This script demonstrates how to send a single plain-text email.

This example initializes a `MailSender` instance and uses the `send_email`
method to send a simple plain-text email to a specified recipient.
"""
from mail_parser.sender import MailSender


def run():
    """
    Initializes the MailSender and sends a plain-text email.
    """
    # TODO: Replace with your actual credentials
    sender = MailSender('your_email', 'your_password')

    sender.send_email(
        to='recipient@example.com',
        subject='Test Email',
        body='This is a test email from a Python script'
    )


if __name__ == '__main__':
    run()
