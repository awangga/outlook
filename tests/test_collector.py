import pytest
from unittest.mock import patch, MagicMock
from outlook_parser.mail_parser.collector import MailCollector

@pytest.fixture
def mail_collector():
    with patch('outlook_parser.mail_parser.collector.OutlookClient') as mock_client_class:
        mock_client_instance = MagicMock()
        mock_client_class.return_value = mock_client_instance
        collector = MailCollector(username='user', password='password')
        yield collector

def test_get_all_emails(mail_collector):
    mail_collector.mail.allIds.return_value = [b'1', b'2']
    with patch.object(mail_collector, '_parse_email', return_value={'id': '1'}) as mock_parse:
        emails = mail_collector.get_all_emails('Inbox')
        assert len(emails) == 2
        mail_collector.mail.select.assert_called_with('Inbox')
        assert mock_parse.call_count == 2

def test_search_emails(mail_collector):
    mail_collector.mail.searchIds.return_value = [b'1', b'2', b'3']
    mail_collector.mail.since_date.return_value = '01-Jan-2024'
    sample_email = {'subject': 'hello', 'body': 'body', 'from': 'sender'}
    with patch.object(mail_collector, '_parse_email', return_value=sample_email) as mock_parse:
        results = mail_collector.search_emails(
            subject_pattern='hello',
            body_pattern='body',
            from_pattern='sender',
            days=30,
            limit=2,
        )
        assert len(results) == 2
        mock_parse.assert_called()
        mail_collector.mail.select.assert_called_with('Inbox')
        mail_collector.mail.searchIds.assert_called_with(
            'ALL',
            'SINCE',
            '01-Jan-2024',
            'SUBJECT',
            '"hello"',
            'BODY',
            '"body"',
            'FROM',
            '"sender"',
        )

def test_save_to_json(mail_collector):
    mock_file = MagicMock()
    with patch('outlook_parser.mail_parser.collector.Path.open', return_value=mock_file) as mock_open, \
         patch('outlook_parser.mail_parser.collector.Path.mkdir') as mock_mkdir, \
         patch('json.dump') as mock_json_dump:
        mock_file.__enter__.return_value = MagicMock()
        mail_collector.save_to_json([{'subject': 'test'}], 'output/test.json')
        mock_mkdir.assert_called()
        assert mock_open.called
        assert mock_json_dump.called

def test_get_emails_since(mail_collector):
    mail_collector.mail.allIdsSince.return_value = [b'1', b'2']
    with patch.object(mail_collector, '_parse_email', return_value={'id': '1'}) as mock_parse:
        emails = mail_collector.get_emails_since(7)
        assert len(emails) == 2
        mail_collector.mail.select.assert_called_with('Inbox')
        assert mock_parse.call_count == 2
