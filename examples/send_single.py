"""
Example: send a single plain-text email
"""
from mail_parser.sender import MailSender


def run():
    # TODO: заменить на реальные учётные данные
    sender = MailSender('your_email', 'your_password')

    sender.send_email(
        to='recipient@example.com',
        subject='Тестовое письмо',
        body='Это тестовое письмо из Python скрипта'
    )


if __name__ == '__main__':
    run()
