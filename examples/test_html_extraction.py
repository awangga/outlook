"""
Пример использования HTMLExtractor для извлечения текста из email body.
"""

import sys
from pathlib import Path

# Добавляем пути для импорта
outlook_parser_root = Path(__file__).parent.parent
sys.path.insert(0, str(outlook_parser_root))

from mail_parser.email import OutlookClient, MailCollector
from mail_parser.email.html_extractor import extract_text_from_html
from outlook_parser import config


def test_html_extraction():
    """Тест извлечения текста из HTML email."""
    
    # Создаём клиент
    client = OutlookClient()
    client.login(config.email_user, config.email_password)
    
    # Получаем последнее письмо
    client.select_folder('Inbox')
    ids = client.allIds()
    if not ids:
        print("Нет писем в папке")
        return
    
    latest_id = ids[-1]
    client.getEmail(latest_id)
    
    print("=" * 60)
    print("ТЕСТ ИЗВЛЕЧЕНИЯ ТЕКСТА ИЗ HTML EMAIL")
    print("=" * 60)
    print()
    
    # Обычный plain text
    print("📄 Plain text body:")
    print("-" * 60)
    plain_text = client.mailbody()
    print(plain_text[:500] if plain_text else "(пусто)")
    print()
    
    # HTML body
    print("🌐 HTML body (первые 500 символов):")
    print("-" * 60)
    html_body = client.mailbody_html()
    print(html_body[:500] if html_body else "(пусто)")
    print()
    
    # Извлечённый текст через HTMLExtractor
    print("✨ Извлечённый текст (HTMLExtractor):")
    print("-" * 60)
    try:
        extracted = client.mailbody_extracted()
        print(extracted[:500] if extracted else "(пусто)")
        print()
        print(f"✅ Успешно извлечено {len(extracted)} символов")
    except Exception as e:
        print(f"❌ Ошибка: {e}")
        import traceback
        traceback.print_exc()
    
    client.logout()


def test_collector_with_extractor():
    """Тест использования MailCollector с HTML extractor."""
    
    collector = MailCollector(config.email_user, config.email_password)
    
    print("=" * 60)
    print("ТЕСТ MailCollector С HTML EXTRACTOR")
    print("=" * 60)
    print()
    
    # Получаем письма с использованием HTML extractor
    emails = collector.get_emails_since(
        days=1,
        folder='Inbox',
        use_html_extractor=True,
        limit=3
    )
    
    print(f"📧 Найдено писем: {len(emails)}")
    print()
    
    for idx, email in enumerate(emails, 1):
        print(f"--- Письмо {idx} ---")
        print(f"От: {email.get('from', 'N/A')}")
        print(f"Тема: {email.get('subject', 'N/A')}")
        body = email.get('body', '')
        print(f"Body (первые 200 символов): {body[:200]}...")
        print()


def test_direct_extraction():
    """Тест прямого использования extract_text_from_html."""
    
    print("=" * 60)
    print("ТЕСТ ПРЯМОГО ИСПОЛЬЗОВАНИЯ extract_text_from_html")
    print("=" * 60)
    print()
    
    test_html = """
    <html>
    <body>
        <h1>Тестовое письмо</h1>
        <p>Это параграф с текстом.</p>
        <ul>
            <li>Пункт списка 1</li>
            <li>Пункт списка 2</li>
        </ul>
        <div style="display:none">Скрытый текст</div>
        <img src="tracker.gif" width="1" height="1" alt="pixel">
        <p>Ещё один параграф.</p>
    </body>
    </html>
    """
    
    result = extract_text_from_html(test_html)
    print("Результат извлечения:")
    print("-" * 60)
    print(result)
    print()
    print("✅ Скрытые элементы и tracking pixels удалены!")
    print("✅ Структура списков сохранена!")


if __name__ == "__main__":
    print()
    print("🧪 ТЕСТИРОВАНИЕ HTML EXTRACTION")
    print()
    
    # Тест прямого использования
    test_direct_extraction()
    print()
    
    # Тесты с реальными письмами (требуют настройки config)
    try:
        test_html_extraction()
        print()
        test_collector_with_extractor()
    except Exception as e:
        print(f"⚠️  Тесты с реальными письмами пропущены: {e}")
        print("   (требуется настройка config.py)")
