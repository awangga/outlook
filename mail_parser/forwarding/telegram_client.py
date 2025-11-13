"""Telegram client for sending messages to Telegram channels.

This module provides a simple interface for sending messages to Telegram
channels using the Telegram Bot API.
"""

import requests
from typing import Optional, Dict, Any
import logging
import html

logger = logging.getLogger(__name__)

# Telegram API limits
MAX_MESSAGE_LENGTH = 4096


class TelegramClient:
    """Client for interacting with Telegram Bot API.
    
    This class provides methods to send messages to Telegram channels
    using the Telegram Bot API.
    """
    
    BASE_URL = "https://api.telegram.org/bot{token}"
    
    def __init__(self, bot_token: str, chat_id: str):
        """Initialize Telegram client.
        
        Args:
            bot_token: Telegram bot token
            chat_id: Telegram chat/channel ID where messages will be sent
        """
        self.bot_token = bot_token
        self.chat_id = chat_id
        self.base_url = self.BASE_URL.format(token=bot_token)
        
    def send_message(
        self, 
        text: str, 
        parse_mode: Optional[str] = "HTML",
        disable_notification: bool = False
    ) -> Dict[str, Any]:
        """Send a message to the configured Telegram chat.
        
        Args:
            text: Message text to send
            parse_mode: Parse mode for message formatting (HTML, Markdown, etc.)
            disable_notification: If True, sends message silently
            
        Returns:
            Dictionary with API response
            
        Raises:
            requests.RequestException: If the request fails
        """
        # Truncate message if too long
        if len(text) > MAX_MESSAGE_LENGTH:
            logger.warning(
                f"Message too long ({len(text)} chars), truncating to {MAX_MESSAGE_LENGTH} chars"
            )
            text = text[:MAX_MESSAGE_LENGTH - 50] + "\n\n... (сообщение обрезано)"
        
        url = f"{self.base_url}/sendMessage"
        
        payload = {
            "chat_id": self.chat_id,
            "text": text,
            "parse_mode": parse_mode,
            "disable_notification": disable_notification,
        }
        
        try:
            response = requests.post(url, json=payload, timeout=10)
            
            # Get detailed error information
            try:
                result = response.json()
            except ValueError:
                result = {}
            
            if response.status_code == 200 and result.get("ok"):
                logger.info(f"✅ Message sent to Telegram chat {self.chat_id}")
                return result
            else:
                # Detailed error information
                error_code = result.get("error_code", response.status_code)
                error_description = result.get("description", response.text or "Unknown error")
                error_params = result.get("parameters", {})
                
                error_msg = (
                    f"Telegram API error {error_code}: {error_description}"
                )
                if error_params:
                    error_msg += f" (Parameters: {error_params})"
                
                logger.error(f"❌ {error_msg}")
                logger.debug(f"Request payload: {payload}")
                logger.debug(f"Response: {response.text}")
                
                raise Exception(error_msg)
                
        except requests.RequestException as e:
            logger.error(f"❌ Failed to send message to Telegram: {e}")
            if hasattr(e, 'response') and e.response is not None:
                try:
                    error_detail = e.response.json()
                    logger.error(f"Error details: {error_detail}")
                except:
                    logger.error(f"Response text: {e.response.text}")
            raise
    
    def send_formatted_email(
        self,
        subject: str,
        from_address: str,
        date: str,
        email_type: str,
        body_preview: Optional[str] = None,
        max_body_length: int = 500
    ) -> Dict[str, Any]:
        """Send a formatted email notification to Telegram.
        
        Args:
            subject: Email subject
            from_address: Sender email address
            date: Email date/time
            email_type: Type of email (e.g., "OPERATIONAL", "JOB_ERROR")
            body_preview: Optional preview of email body
            max_body_length: Maximum length of body preview
            
        Returns:
            Dictionary with API response
        """
        # Escape HTML special characters in user content
        def escape_html(text: str) -> str:
            """Escape HTML special characters."""
            if not text:
                return ""
            # Escape HTML entities
            text = html.escape(str(text))
            # But keep our HTML tags intact by temporarily replacing them
            # This is a simple approach - for more complex cases, consider using a proper HTML parser
            return text
        
        # Format message based on email type
        if email_type == "JOB_ERROR":
            emoji = "🔴"
            type_label = "ОШИБКА ДЖОБА"
        elif email_type == "OPERATIONAL":
            emoji = "🔵"
            type_label = "ОПЕРАЦИОННОЕ"
        else:
            emoji = "📧"
            type_label = "EMAIL"
        
        # Escape user-provided content to prevent HTML injection
        safe_subject = escape_html(subject)
        safe_from = escape_html(from_address)
        safe_date = escape_html(str(date))
        
        # Build message text
        message_parts = [
            f"{emoji} <b>{type_label}</b>",
            "",
            f"<b>От:</b> {safe_from}",
            f"<b>Тема:</b> {safe_subject}",
            f"<b>Дата:</b> {safe_date}",
        ]
        
        if body_preview:
            # Clean and escape body preview
            preview = str(body_preview)[:max_body_length]
            # Remove or escape problematic characters
            preview = escape_html(preview)
            # Remove excessive whitespace and newlines
            preview = "\n".join(line.strip() for line in preview.split("\n") if line.strip())[:max_body_length]
            
            if len(str(body_preview)) > max_body_length:
                preview += "..."
            
            message_parts.extend([
                "",
                "<b>Превью:</b>",
                preview
            ])
        
        message_text = "\n".join(message_parts)
        
        # Ensure message doesn't exceed Telegram limit
        if len(message_text) > MAX_MESSAGE_LENGTH:
            # Truncate preview if needed
            available_length = (
                MAX_MESSAGE_LENGTH - 
                len("\n".join(message_parts[:-3])) -  # Header length
                50  # Safety margin
            )
            if body_preview and available_length > 0:
                preview = escape_html(str(body_preview)[:available_length])
                if len(str(body_preview)) > available_length:
                    preview += "..."
                message_parts[-1] = preview
                message_text = "\n".join(message_parts)
        
        return self.send_message(message_text)
    
    def test_connection(self) -> bool:
        """Test connection to Telegram API.
        
        Returns:
            True if connection is successful, False otherwise
        """
        try:
            url = f"{self.base_url}/getMe"
            response = requests.get(url, timeout=5)
            response.raise_for_status()
            result = response.json()
            
            if result.get("ok"):
                bot_info = result.get("result", {})
                logger.info(f"✅ Telegram bot connected: @{bot_info.get('username', 'unknown')}")
                return True
            return False
        except Exception as e:
            logger.error(f"❌ Failed to connect to Telegram: {e}")
            return False

