"""
Example: send an HTML email
"""
from mail_parser.sender import MailSender


def run():
    # TODO: заменить на реальные учётные данные
    sender = MailSender('your_email', 'your_password')

    html_body = """
    <h1>Заголовок письма</h1>
    <p>Это <b>HTML</b> письмо с <i>форматированием</i>.</p>
    <ul>
        <li>Пункт 1</li>
        <li>Пункт 2</li>
    </ul>
    """

    sender.send_email(
        to='recipient@example.com',
        subject='HTML письмо',
        body=html_body,
        html=True
    )


if __name__ == '__main__':
    run()
