"""Custom exceptions for mail_parser package."""


class MailParserError(Exception):
    """Base exception for mail_parser errors."""
    pass


class AuthenticationError(MailParserError):
    """Raised when email authentication fails."""
    pass


class ConnectionError(MailParserError):
    """Raised when connection to email server fails."""
    pass


class EmailNotFoundError(MailParserError):
    """Raised when requested email is not found."""
    pass


class ParsingError(MailParserError):
    """Raised when email parsing fails."""
    pass


class TelegramError(MailParserError):
    """Raised when Telegram API operations fail."""
    pass

