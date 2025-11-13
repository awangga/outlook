# Email to Telegram Forwarder

Система для автоматической пересылки email сообщений в Telegram канал с классификацией по типам.

## Возможности

- ✅ Парсинг заголовков email сообщений
- ✅ Автоматическая классификация сообщений (операционные / ошибки джобов)
- ✅ Пересылка в Telegram канал с форматированием
- ✅ Гибкая настройка тегов и паттернов для классификации
- ✅ Поддержка непрерывного мониторинга
- ✅ Дедупликация обработанных сообщений

## Архитектура

Проект состоит из следующих модулей:

### 1. `telegram_client.py`
Клиент для работы с Telegram Bot API. Отвечает за отправку сообщений в канал.

**Основные методы:**
- `send_message()` - отправка обычного сообщения
- `send_formatted_email()` - отправка форматированного email уведомления
- `test_connection()` - проверка подключения к Telegram

### 2. `email_classifier.py`
Модуль классификации email по заголовкам и теме письма.

**Типы сообщений:**
- `OPERATIONAL` - операционные сообщения
- `JOB_ERROR` - ошибки джобов
- `UNKNOWN` - неклассифицированные сообщения

**Способы классификации:**
1. По тегам в теме письма (например, `[ERROR]`, `[OPERATIONAL]`)
2. По regex паттернам в теме
3. По кастомным заголовкам (например, `X-Mail-Type`)

### 3. `email_monitor.py`
Основной сервис для мониторинга и пересылки email.

**Основные методы:**
- `process_email()` - обработка одного письма
- `monitor_recent_emails()` - мониторинг недавних писем
- `monitor_all_emails()` - мониторинг всех писем в папке
- `run_continuous_monitoring()` - непрерывный мониторинг

## Установка

1. Установите зависимости:
```bash
pip install -r requirements.txt
# или
pip install python-dotenv pytz beautifulsoup4 lxml requests
```

2. Настройте переменные окружения в файле `.env`:
```env
# Email настройки
EMAIL_USER=your-email@example.com
EMAIL_PASSWORD=your-password
IMAP_SERVER=your-imap-server.com
IMAP_PORT=993

# Telegram настройки (обязательно)
TELEGRAM_BOT_TOKEN=your-bot-token
TELEGRAM_CHAT_ID=your-chat-id
```

## Использование

### Базовый пример

```python
from mail_parser.collector import MailCollector
from mail_parser.telegram_client import TelegramClient
from mail_parser.email_classifier import EmailClassifier
from mail_parser.email_monitor import EmailMonitor

# Инициализация компонентов
collector = MailCollector("email@example.com", "password")
telegram = TelegramClient("bot_token", "chat_id")
classifier = EmailClassifier()
monitor = EmailMonitor(collector, telegram, classifier)

# Обработка недавних писем
stats = monitor.monitor_recent_emails(days=7, folder="Inbox")
print(f"Обработано: {stats['processed']}, Переслано: {stats['forwarded']}")
```

### Непрерывный мониторинг

```python
# Запуск непрерывного мониторинга (проверка каждые 5 минут)
monitor.run_continuous_monitoring(
    check_interval=300,
    folder="Inbox",
    days=1
)
```

### Кастомная классификация

```python
# Настройка собственных тегов и паттернов
classifier = EmailClassifier(
    job_error_tags=["[ERROR]", "[FAILED]", "ОШИБКА ДЖОБА"],
    operational_tags=["[OPERATIONAL]", "[OP]", "ОПЕРАЦИОННОЕ"],
    job_error_patterns=[r"(?i)error.*job", r"(?i)джоб.*упал"],
    operational_patterns=[r"(?i)operational", r"(?i)операционн"]
)

monitor = EmailMonitor(collector, telegram, classifier)
```

## Теги для классификации

### Теги для ошибок джобов (по умолчанию):
- `[ERROR]`
- `[FAILED]`
- `[FAILURE]`
- `[JOB_ERROR]`
- `[JOB_FAILED]`
- `ERROR:`
- `FAILED:`
- `ОШИБКА`
- `ОШИБКА ДЖОБА`
- `ДЖОБ УПАЛ`
- `JOB ERROR`
- `JOB FAILED`

### Теги для операционных сообщений (по умолчанию):
- `[OPERATIONAL]`
- `[OP]`
- `[INFO]`
- `[NOTIFICATION]`
- `ОПЕРАЦИОННОЕ`
- `ОПЕРАЦИЯ`
- `УВЕДОМЛЕНИЕ`

## Формат сообщений в Telegram

Сообщения в Telegram форматируются следующим образом:

**Ошибки джобов:**
```
🔴 ОШИБКА ДЖОБА

От: sender@example.com
Тема: [ERROR] Job failed
Дата: 2024-01-15 10:30:00

Превью:
[Первые 500 символов тела письма]
```

**Операционные сообщения:**
```
🔵 ОПЕРАЦИОННОЕ

От: sender@example.com
Тема: [OPERATIONAL] System notification
Дата: 2024-01-15 10:30:00

Превью:
[Первые 500 символов тела письма]
```

## Примеры использования

См. файл `examples/telegram_forwarder.py` для полного примера использования.

## Безопасность

⚠️ **Важно:**
- Не храните токены и пароли в коде
- Используйте файл `.env` для конфиденциальных данных
- Добавьте `.env` в `.gitignore`
- Регулярно обновляйте токены при необходимости

## Расширение функциональности

### Добавление новых типов сообщений

1. Добавьте новый тип в `EmailType` enum в `email_classifier.py`
2. Расширьте логику классификации в `EmailClassifier`
3. Добавьте форматирование в `TelegramClient.send_formatted_email()`

### Сохранение истории обработанных писем

Для сохранения списка обработанных ID между запусками:

```python
import json
from pathlib import Path

# Загрузка
processed_file = Path("processed_ids.json")
if processed_file.exists():
    processed_ids = set(json.loads(processed_file.read_text()))
else:
    processed_ids = set()

monitor = EmailMonitor(collector, telegram, classifier, processed_ids)

# Сохранение после обработки
processed_file.write_text(json.dumps(list(monitor.processed_ids)))
```

## Устранение неполадок

### Telegram не получает сообщения
1. Проверьте правильность bot token и chat ID
2. Убедитесь, что бот добавлен в канал/чат
3. Проверьте права бота на отправку сообщений

### Письма не классифицируются
1. Проверьте наличие тегов в теме письма
2. Настройте кастомные теги/паттерны в `EmailClassifier`
3. Проверьте логи для отладки

### Ошибки подключения к email
1. Проверьте настройки IMAP сервера
2. Убедитесь в правильности логина и пароля
3. Проверьте доступность сервера

