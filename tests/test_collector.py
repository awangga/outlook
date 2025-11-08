import pytest
from unittest.mock import patch, MagicMock
from mail_parser.collector import MailCollector

@pytest.fixture
def mail_collector():
    with patch('mail_parser.collector.OutlookClient') as mock_client_class:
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
    mock_emails = [
        {'subject': 'hello world', 'body': 'this is a test', 'from': 'a@a.com'},
        {'subject': 'another email', 'body': 'another test', 'from': 'b@b.com'},
        {'subject': 'hello again', 'body': 'yet another test', 'from': 'a@a.com'},
    ]
    with patch.object(mail_collector, 'get_all_emails', return_value=mock_emails) as mock_get_all:
        # Search by subject
        filtered = mail_collector.search_emails(subject_pattern='hello')
        assert len(filtered) == 2

        # Search by body
        filtered = mail_collector.search_emails(body_pattern='yet another')
        assert len(filtered) == 1

        # Search by sender
        filtered = mail_collector.search_emails(from_pattern='b@b.com')
        assert len(filtered) == 1

        # Search by multiple criteria
        filtered = mail_collector.search_emails(subject_pattern='hello', from_pattern='a@a.com')
        assert len(filtered) == 2

def test_save_to_json(mail_collector):
    with patch('builtins.open', new_callable=MagicMock) as mock_open:
        with patch('json.dump') as mock_json_dump:
            mail_collector.save_to_json([{'subject': 'test'}], 'test.json')
            mock_open.assert_called_with('test.json', 'w', encoding='utf-8')
            assert mock_json_dump.called

def test_get_emails_since(mail_collector):
    mail_collector.mail.allIdsSince.return_value = [b'1', b'2']
    with patch.object(mail_collector, '_parse_email', return_value={'id': '1'}) as mock_parse:
        emails = mail_collector.get_emails_since(7)
        assert len(emails) == 2
        mail_collector.mail.select.assert_called_with('Inbox')
        assert mock_parse.call_count == 2
