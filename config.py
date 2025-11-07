"""Модуль для загрузки переменных окружения из .env файла."""

import os
from pathlib import Path
from typing import Optional
from dotenv import load_dotenv



ENV_PATH = Path(".env")
load_dotenv(ENV_PATH if ENV_PATH.exists() else None, override=False)

# Чтение переменных окружения
# Для корпоративной почты mos.ru (owa.mos.ru - Outlook Web Access)
imap_server = os.getenv("IMAP_SERVER")
imap_port = int(os.getenv("IMAP_PORT", "993"))

smtp_server = os.getenv("SMTP_SERVER")
smtp_port = int(os.getenv("SMTP_PORT", "587"))

email_user: Optional[str] = os.getenv("EMAIL_USER")
email_password: Optional[str] = os.getenv("EMAIL_PASSWORD")
