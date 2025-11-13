"""Example script for forwarding emails to Telegram.

This script demonstrates how to use the EmailMonitor service to
monitor emails and forward them to a Telegram channel.
"""

import os
import sys
import logging
from pathlib import Path

# Add parent directory to path for imports
sys.path.insert(0, str(Path(__file__).parent.parent))

from mail_parser.email import MailCollector
from mail_parser.forwarding import TelegramClient, EmailClassifier, EmailMonitor
from config import (
    email_user,
    email_password,
    telegram_bot_token,
    telegram_chat_id
)

# Enable debug logging to see detailed error messages
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)


def main():
    """Main function to run email monitoring and forwarding."""
    
    # Check required configuration
    if not email_user or not email_password:
        print("❌ Error: EMAIL_USER and EMAIL_PASSWORD must be set in .env file")
        return
    
    if not telegram_bot_token or not telegram_chat_id:
        print("❌ Error: TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID must be set in .env file")
        print("   Example: TELEGRAM_BOT_TOKEN=your-bot-token")
        print("            TELEGRAM_CHAT_ID=your-chat-id")
        return
    
    print("🚀 Starting Email to Telegram Forwarder")
    print(f"📧 Email account: {email_user}")
    print(f"💬 Telegram chat ID: {telegram_chat_id}")
    if telegram_chat_id and telegram_chat_id.startswith('-'):
        print("   (Группа/Канал)")
    else:
        print("   (Личный чат)")
    print()
    
    # Initialize components
    print("📦 Initializing components...")
    
    # Email collector
    collector = MailCollector(email_user, email_password)
    print("✅ Email collector initialized")
    
    # Telegram client
    telegram = TelegramClient(telegram_bot_token, telegram_chat_id)
    
    # Test Telegram connection
    if not telegram.test_connection():
        print("❌ Failed to connect to Telegram. Check bot token and chat ID.")
        return
    print("✅ Telegram client initialized")
    
    # Email classifier
    # Uses default tags and patterns that include SQL Server Job System support
    # You can customize by passing job_error_tags, operational_tags, etc.
    classifier = EmailClassifier()
    print("✅ Email classifier initialized")
    
    # Email monitor
    monitor = EmailMonitor(
        email_collector=collector,
        telegram_client=telegram,
        classifier=classifier
    )
    print("✅ Email monitor initialized")
    print()
    
    # Process recent emails (last 7 days)
    print("=" * 60)
    print("Processing recent emails...")
    print("=" * 60)
    
    stats = monitor.monitor_recent_emails(
        days=7,
        folder="Inbox",
        only_unread=False  # Set to True to only process unread emails
    )
    
    print()
    print("=" * 60)
    print("📊 Statistics:")
    print(f"  Total processed: {stats['processed']}")
    print(f"  Forwarded to Telegram: {stats['forwarded']}")
    print(f"  Skipped: {stats['skipped']}")
    print("=" * 60)
    
    # Uncomment to run continuous monitoring
    # print()
    # print("🔄 Starting continuous monitoring...")
    # print("Press Ctrl+C to stop")
    # monitor.run_continuous_monitoring(
    #     check_interval=300,  # Check every 5 minutes
    #     folder="Inbox",
    #     days=1
    # )


if __name__ == "__main__":
    main()

