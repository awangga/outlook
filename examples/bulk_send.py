"""
Example: bulk send to multiple recipients
"""
from mail_parser.sender import MailSender


def run():
    # TODO: заменить на реальные учётные данные
    sender = MailSender('your_email', 'your_password')

    recipients = [
        'user1@example.com',
        'user2@example.com',
        'user3@example.com'
    ]

    results = sender.send_bulk_emails(
        recipients=recipients,
        subject='Массовая рассылка',
        body='Это письмо отправлено всем получателям'
    )

    # Проверяем результаты
    for email, success in results.items():
        status = "✅" if success else "❌"
        print(f"{status} {email}")


if __name__ == '__main__':
    run()
