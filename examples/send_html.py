"""
This script demonstrates how to send an HTML email.

This example initializes a `MailSender` instance, creates an HTML string for the
email body, and then uses the `send_email` method with the `html` parameter set
to `True` to send the email.
"""
from mail_parser.sender import MailSender


def run():
    """
    Initializes the MailSender and sends an email with an HTML body.
    """
    # TODO: Replace with your actual credentials
    sender = MailSender('your_email', 'your_password')

    html_body = """
    <h1>Email Subject</h1>
    <p>This is an <b>HTML</b> email with <i>formatting</i>.</p>
    <ul>
        <li>Item 1</li>
        <li>Item 2</li>
    </ul>
    """

    sender.send_email(
        to='recipient@example.com',
        subject='HTML Email',
        body=html_body,
        html=True
    )


if __name__ == '__main__':
    run()
