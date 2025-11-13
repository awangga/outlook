"""
Пример использования Docling для парсинга вложений в email.

Требует установки: pip install 'outlook-parser[docling]'
"""

import sys
from pathlib import Path

# Добавляем пути для импорта
outlook_parser_root = Path(__file__).parent.parent
sys.path.insert(0, str(outlook_parser_root))

from mail_parser.email import MailCollector
from outlook_parser import config


def main():
    """Пример парсинга email с извлечением текста из вложений."""
    
    collector = MailCollector(config.email_user, config.email_password)
    
    print("=" * 60)
    print("ПАРСИНГ EMAIL С ИЗВЛЕЧЕНИЕМ ТЕКСТА ИЗ ВЛОЖЕНИЙ")
    print("=" * 60)
    print()
    
    # Получаем письма с парсингом вложений
    emails = collector.get_emails_since(
        days=7,
        folder='Inbox',
        parse_attachments=True,  # Включаем парсинг вложений
        limit=5
    )
    
    print(f"📧 Найдено писем: {len(emails)}")
    print()
    
    for idx, email in enumerate(emails, 1):
        print(f"--- Письмо {idx} ---")
        print(f"От: {email.get('from', 'N/A')}")
        print(f"Тема: {email.get('subject', 'N/A')}")
        print(f"Дата: {email.get('date', 'N/A')}")
        
        attachments = email.get('attachments', [])
        print(f"Вложений: {len(attachments)}")
        
        for att_idx, attachment in enumerate(attachments, 1):
            filename = attachment.get('filename', 'N/A')
            content_type = attachment.get('content_type', 'N/A')
            extracted_text = attachment.get('extracted_text')
            text_extracted = attachment.get('text_extracted', False)
            
            print(f"  Вложение {att_idx}: {filename}")
            print(f"    Тип: {content_type}")
            print(f"    Текст извлечён: {'✅' if text_extracted else '❌'}")
            
            if extracted_text:
                preview = extracted_text[:200] if len(extracted_text) > 200 else extracted_text
                print(f"    Превью текста: {preview}...")
            print()
        
        print()


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"❌ Ошибка: {e}")
        import traceback
        traceback.print_exc()

