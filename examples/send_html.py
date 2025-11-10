"""
Example: send an HTML email

Shows how to send a simple HTML-formatted message. Replace credentials
and recipient address before running.
"""
from mail_parser.sender import MailSender


def run():
    # TODO: replace with real credentials
    sender = MailSender('your_email', 'your_password')

    html_body = """
    <h1>Email Title</h1>
    <p>This is an <b>HTML</b> email with <i>formatting</i>.</p>
    <ul>
        <li>Item 1</li>
        <li>Item 2</li>
    </ul>
    """

    sender.send_email(
        to='recipient@example.com',
        subject='HTML email',
        body=html_body,
        html=True
    )


if __name__ == '__main__':
    run()
