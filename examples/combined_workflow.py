"""
Example: combined workflow — collect stats and send an HTML report
"""
from mail_parser.collector import MailCollector
from mail_parser.sender import MailSender
from datetime import datetime
from outlook_parser.logger import logger


def run():
    # TODO: заменить на реальные учётные данные
    collector = MailCollector('your_email', 'your_password')

    all_emails = collector.get_emails_since(days=1, folder='Inbox')
    unread_emails = collector.get_emails_since(days=1, folder='Inbox', only_unread=True)
# TODO: заменить на реальные учётные данные
    report = f"""
    <h2>Ежедневный отчёт по почте</h2>
    <p>Дата: {datetime.now().strftime('%d.%m.%Y %H:%M')}</p>

    <h3>Статистика:</h3>
    <ul>
        <li>Всего писем за сутки: {len(all_emails)}</li>
        <li>Непрочитанных: {len(unread_emails)}</li>
    </ul>

    <h3>Последние непрочитанные:</h3>
    <ol>
    """

    for email in unread_emails[:10]:  # Первые 10
        report += f"""
        <li>
            <strong>{email['subject']}</strong><br>
            От: {email['from']}<br>
            Дата: {email['date']}
        </li>
        """

    report += "</ol>"

    # TODO: заменить на реальные учётные данные
    sender = MailSender('your_email', 'your_password')
    sender.send_email(
        to='myemail@example.com',
        subject=f'Отчёт по почте {datetime.now().strftime("%d.%m.%Y")}',
        body=report,
        html=True
    )

    logger.info("✅ Отчёт отправлен")


if __name__ == '__main__':
    run()
