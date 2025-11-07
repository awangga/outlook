from .client import OutlookClient
import logging
from typing import Dict, List

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

class MailSender:
    """
    Класс для отправки писем.
    """
    
    def __init__(self, username: str, password: str):
        """
        Инициализация и авторизация.
        
        Args:
            username: Логин
            password: Пароль
        """
        self.mail = OutlookClient()
        self.username = username
        self._authorize(username, password)
    
    def _authorize(self, username: str, password: str) -> None:
        """Авторизация"""
        try:
            self.mail.login(username, password)
            logger.info(f"✅ Авторизация для отправки: {username}")
        except Exception as e:
            logger.error(f"❌ Ошибка авторизации: {e}")
            raise
    
    def send_email(
        self,
        to: str,
        subject: str,
        body: str,
        html: bool = False
    ) -> bool:
        """
        Отправка письма.
        
        Args:
            to: Адрес получателя
            subject: Тема письма
            body: Тело письма
            html: True если body содержит HTML
            
        Returns:
            True если отправка успешна
        """
        try:
            # Если HTML, добавляем обёртку
            if html and not body.startswith('<html'):
                body = f"<html><body>{body}</body></html>"
            
            self.mail.sendEmail(to, subject, body)
            logger.info(f"✅ Письмо отправлено: {to}")
            return True
            
        except Exception as e:
            logger.error(f"❌ Ошибка отправки письма {to}: {e}")
            return False
    
    def send_bulk_emails(
        self,
        recipients: List[str],
        subject: str,
        body: str,
        html: bool = False
    ) -> Dict[str, bool]:
        """
        Массовая отправка писем.
        
        Args:
            recipients: Список получателей
            subject: Тема
            body: Тело
            html: HTML формат
            
        Returns:
            Словарь {email: успех/неудача}
        """
        results = {}
        
        logger.info(f"📤 Начало массовой рассылки: {len(recipients)} получателей")
        
        for i, recipient in enumerate(recipients, 1):
            success = self.send_email(recipient, subject, body, html)
            results[recipient] = success
            
            if i % 10 == 0:
                logger.info(f"⏳ Отправлено {i}/{len(recipients)} писем...")
        
        success_count = sum(results.values())
        logger.info(f"✅ Успешно отправлено: {success_count}/{len(recipients)}")
        
        return results
    
    def forward_email(
        self,
        original_email: Dict,
        to: str,
        add_prefix: bool = True
    ) -> bool:
        """
        Пересылка письма.
        
        Args:
            original_email: Словарь с данными оригинального письма
            to: Получатель
            add_prefix: Добавить "Fwd: " к теме
            
        Returns:
            True если успешно
        """
        subject = original_email['subject']
        if add_prefix and not subject.startswith('Fwd:'):
            subject = f"Fwd: {subject}"
        
        # Формируем тело с информацией об оригинале
        body = f"""
---------- Переслано ----------
От: {original_email['from']}
Дата: {original_email['date']}
Тема: {original_email['subject']}

{original_email['body']}
"""
        
        return self.send_email(to, subject, body)
