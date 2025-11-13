"""This module loads environment variables from a .env file.

It provides a centralized way to manage configuration parameters for the email
client, such as server addresses, ports, and user credentials. The variables
are loaded using the `dotenv` library, allowing for easy configuration without
hardcoding sensitive information.
"""

import os
from pathlib import Path
from typing import Optional
from dotenv import load_dotenv


BASE_DIR = Path(__file__).resolve().parent
ENV_PATH = BASE_DIR / ".env"
if not ENV_PATH.exists():
    # Fall back to the project root (one directory up) when installed as a package.
    ENV_PATH = BASE_DIR.parent / ".env"

load_dotenv(ENV_PATH if ENV_PATH.exists() else None, override=False)

# Reading environment variables
# For corporate mail mos.ru (owa.mos.ru - Outlook Web Access)

#: The hostname or IP address of the IMAP server.
imap_server = os.getenv("IMAP_SERVER")

#: The port number for the IMAP server. Defaults to 993 for IMAP over SSL.
imap_port = int(os.getenv("IMAP_PORT", "993"))

#: The hostname or IP address of the SMTP server.
smtp_server = os.getenv("SMTP_SERVER")

#: The port number for the SMTP server. Defaults to 587 for SMTP with STARTTLS.
smtp_port = int(os.getenv("SMTP_PORT", "587"))

#: The username for the email account.
email_user: Optional[str] = os.getenv("EMAIL_USER")

#: The password for the email account.
email_password: Optional[str] = os.getenv("EMAIL_PASSWORD")

# Telegram Bot Configuration
#: Telegram bot token (extract from bot URL)
telegram_bot_token: Optional[str] = os.getenv("TELEGRAM_BOT_TOKEN")

#: Telegram chat/channel ID where messages will be sent
telegram_chat_id: Optional[str] = os.getenv("TELEGRAM_CHAT_ID")


def validate_config() -> None:
    """Validate that required configuration is present.
    
    Raises:
        ValueError: If required configuration is missing.
    """
    errors = []
    
    if not imap_server:
        errors.append("IMAP_SERVER is not set in .env file")
    if not smtp_server:
        errors.append("SMTP_SERVER is not set in .env file")
    if not email_user:
        errors.append("EMAIL_USER is not set in .env file")
    if not email_password:
        errors.append("EMAIL_PASSWORD is not set in .env file")
    
    if errors:
        error_msg = "Configuration errors:\n" + "\n".join(f"  - {e}" for e in errors)
        raise ValueError(error_msg)
