import pytest
from unittest.mock import patch, MagicMock
from mail_parser.sender import MailSender

@pytest.fixture
def mail_sender():
    with patch('mail_parser.sender.OutlookClient') as mock_client_class:
        mock_client_instance = MagicMock()
        mock_client_class.return_value = mock_client_instance
        sender = MailSender(username='user', password='password')
        yield sender

def test_send_email(mail_sender):
    mail_sender.send_email('recipient', 'subject', 'body')
    assert mail_sender.mail.sendEmail.called

def test_send_bulk_emails(mail_sender):
    recipients = ['test1@test.com', 'test2@test.com']
    mail_sender.send_bulk_emails(recipients, 'subject', 'body')
    assert mail_sender.mail.sendEmail.call_count == 2

def test_forward_email(mail_sender):
    original_email = {
        'subject': 'Original Subject',
        'from': 'original@sender.com',
        'date': '2023-01-01',
        'body': 'This is the original body.'
    }
    mail_sender.forward_email(original_email, 'forward@recipient.com')
    mail_sender.mail.sendEmail.assert_called_with(
        'forward@recipient.com',
        'Fwd: Original Subject',
        '\n---------- Переслано ----------\nОт: original@sender.com\nДата: 2023-01-01\nТема: Original Subject\n\nThis is the original body.\n'
    )
