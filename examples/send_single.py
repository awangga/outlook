"""
Example: send a single plain-text email

Simple example showing how to send a one-off plain-text message.
"""
from mail_parser.sender import MailSender


def run():
    # TODO: replace with real credentials
    sender = MailSender('your_email', 'your_password')

    sender.send_email(
        to='recipient@example.com',
        subject='Test email',
        body='This is a test email from a Python script'
    )


if __name__ == '__main__':
    run()
