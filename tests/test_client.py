import pytest
from unittest.mock import patch, MagicMock
from outlook_parser.mail_parser.client import OutlookClient

@pytest.fixture
def mock_mail_client():
    with patch('outlook_parser.mail_parser.client.imaplib.IMAP4_SSL') as mock_imap_class, \
         patch('outlook_parser.mail_parser.client.smtplib.SMTP') as mock_smtp_class:

        mock_imap_instance = MagicMock()
        mock_smtp_instance = MagicMock()
        mock_imap_class.return_value = mock_imap_instance
        mock_smtp_class.return_value = mock_smtp_instance
        mock_smtp_instance.__enter__.return_value = mock_smtp_instance
        mock_smtp_instance.__exit__.return_value = False

        client = OutlookClient()
        # We need to manually assign the mock instances to the client attributes
        # because the original __init__ is not called in the test.
        client.imap = mock_imap_instance
        client.smtp = mock_smtp_instance

        yield client, mock_imap_instance, mock_smtp_instance


def test_login(mock_mail_client):
    client, mock_imap, _ = mock_mail_client
    mock_imap.login.return_value = ('OK', [b'Login successful'])
    client.login('user', 'password')
    mock_imap.login.assert_called_with('user', 'password')

def test_logout(mock_mail_client):
    client, mock_imap, _ = mock_mail_client
    mock_imap.logout.return_value = ('BYE', [b'Logged out'])
    client.logout()
    mock_imap.logout.assert_called()

def test_send_email(mock_mail_client):
    client, _, mock_smtp = mock_mail_client
    client.username = 'user'
    client.password = 'password'
    client.sendEmail('recipient', 'subject', 'body')
    mock_smtp.send_message.assert_called()

def test_all_ids_since(mock_mail_client):
    client, mock_imap, _ = mock_mail_client
    mock_imap.uid.return_value = ('OK', [b'1 2 3'])
    client.since_date = MagicMock(return_value='01-Jan-2024')
    ids = client.allIdsSince(7)
    assert ids == [b'1', b'2', b'3']
    mock_imap.uid.assert_called_with('SEARCH', None, 'SINCE', '01-Jan-2024')

def test_unread_ids(mock_mail_client):
    client, mock_imap, _ = mock_mail_client
    mock_imap.uid.return_value = ('OK', [b'4 5'])
    ids = client.unreadIds()
    assert ids == [b'4', b'5']
    mock_imap.uid.assert_called_with('SEARCH', None, 'UNSEEN')


def test_read_ids_since_uses_since_date(mock_mail_client):
    client, mock_imap, _ = mock_mail_client
    mock_imap.uid.return_value = ('OK', [b'10 11'])
    client.since_date = MagicMock(return_value='05-Jan-2024')
    ids = client.readIdsSince(5)
    assert ids == [b'10', b'11']
    mock_imap.uid.assert_called_with('SEARCH', None, 'SINCE', '05-Jan-2024', 'SEEN')

def test_get_ids_with_word(mock_mail_client):
    client, _, _ = mock_mail_client
    with patch.object(client, 'getEmail') as mock_get_email, \
         patch.object(client, 'mailbody', side_effect=['hello world', 'another email']) as mock_mailbody:
        ids = client.getIdswithWord([b'1', b'2'], 'hello')
        assert ids == [b'1']
        assert mock_get_email.call_count == 2
        assert mock_mailbody.call_count == 2
