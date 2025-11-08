import pytest
from unittest.mock import patch, MagicMock
from mail_parser.client import OutlookClient

@pytest.fixture
def mock_mail_client():
    with patch('mail_parser.client.imaplib.IMAP4_SSL') as mock_imap_class:
        mock_imap_instance = MagicMock()
        mock_imap_class.return_value = mock_imap_instance

        client = OutlookClient()
        client.imap = mock_imap_instance
        yield client, mock_imap_instance

def test_read_ids_since_bug(mock_mail_client):
    client, mock_imap = mock_mail_client
    mock_imap.search.return_value = ('OK', [b'1 2 3'])
    # This call should not raise an exception after the fix
    client.readIdsSince(7)
