# Архитектура Email to Telegram Forwarder

## Общая схема

```
┌─────────────────┐
│  Email Server   │
│   (IMAP/OWA)    │
└────────┬────────┘
         │
         │ Fetch emails
         ▼
┌─────────────────┐
│ MailCollector   │  ◄─── Существующий модуль
│                 │       (парсинг email)
└────────┬────────┘
         │
         │ Parsed email data
         ▼
┌─────────────────┐
│ EmailClassifier │  ◄─── Новый модуль
│                 │       (классификация по заголовкам)
└────────┬────────┘
         │
         │ EmailType: OPERATIONAL | JOB_ERROR
         ▼
┌─────────────────┐
│  EmailMonitor   │  ◄─── Новый модуль
│                 │       (оркестрация процесса)
└────────┬────────┘
         │
         │ Filtered emails
         ▼
┌─────────────────┐
│TelegramClient   │  ◄─── Новый модуль
│                 │       (отправка в Telegram)
└────────┬────────┘
         │
         │ Send message
         ▼
┌─────────────────┐
│ Telegram Channel│
│   (Chat/Group)  │
└─────────────────┘
```

## Компоненты

### 1. MailCollector (существующий)
**Назначение:** Получение и парсинг email из почтового ящика

**Основные методы:**
- `get_all_emails()` - получить все письма
- `get_emails_since()` - получить письма за период
- `get_unread_emails()` - получить непрочитанные письма
- `_parse_email()` - парсинг одного письма

**Выходные данные:**
```python
{
    'id': 'email_id',
    'subject': 'Тема письма',
    'from': 'sender@example.com',
    'to': 'recipient@example.com',
    'date': '2024-01-15 10:30:00',
    'body': 'Тело письма',
    'headers': {...}
}
```

### 2. EmailClassifier (новый)
**Назначение:** Классификация email по заголовкам и теме

**Логика классификации:**
1. Проверка тегов в теме письма
2. Проверка regex паттернов
3. Проверка кастомных заголовков (X-Mail-Type)

**Типы сообщений:**
- `OPERATIONAL` - операционные сообщения
- `JOB_ERROR` - ошибки джобов
- `UNKNOWN` - неклассифицированные

**Конфигурация:**
- Теги для ошибок: `[ERROR]`, `[FAILED]`, `ОШИБКА ДЖОБА`, etc.
- Теги для операционных: `[OPERATIONAL]`, `[OP]`, `ОПЕРАЦИОННОЕ`, etc.
- Regex паттерны для более сложной логики

### 3. EmailMonitor (новый)
**Назначение:** Оркестрация процесса мониторинга и пересылки

**Основные функции:**
- Координация работы всех компонентов
- Дедупликация обработанных писем
- Статистика обработки
- Непрерывный мониторинг

**Режимы работы:**
1. **Разовая обработка:** `monitor_recent_emails()` - обработать письма за период
2. **Непрерывный мониторинг:** `run_continuous_monitoring()` - постоянная проверка

### 4. TelegramClient (новый)
**Назначение:** Отправка сообщений в Telegram канал

**Методы:**
- `send_message()` - отправка обычного сообщения
- `send_formatted_email()` - отправка форматированного email уведомления
- `test_connection()` - проверка подключения

**Форматирование:**
- HTML форматирование для читаемости
- Эмодзи для визуального различия типов
- Превью тела письма (первые 500 символов)

## Поток данных

### Типичный сценарий обработки:

1. **Инициализация:**
   ```python
   collector = MailCollector(email, password)
   telegram = TelegramClient(bot_token, chat_id)
   classifier = EmailClassifier()
   monitor = EmailMonitor(collector, telegram, classifier)
   ```

2. **Получение писем:**
   ```python
   emails = collector.get_emails_since(days=7)
   ```

3. **Обработка каждого письма:**
   ```python
   for email in emails:
       email_type = classifier.classify(email)
       if email_type in [OPERATIONAL, JOB_ERROR]:
           telegram.send_formatted_email(...)
   ```

4. **Дедупликация:**
   - Используется set `processed_ids` для отслеживания обработанных писем
   - Предотвращает повторную обработку

## Расширяемость

### Добавление нового типа сообщений:

1. Добавить в `EmailType` enum:
   ```python
   class EmailType(Enum):
       OPERATIONAL = "OPERATIONAL"
       JOB_ERROR = "JOB_ERROR"
       NEW_TYPE = "NEW_TYPE"  # Новый тип
   ```

2. Расширить классификатор:
   ```python
   classifier = EmailClassifier(
       new_type_tags=["[NEW_TAG]"],
       new_type_patterns=[r"pattern"]
   )
   ```

3. Добавить форматирование в TelegramClient:
   ```python
   if email_type == "NEW_TYPE":
       emoji = "🟢"
       type_label = "НОВЫЙ ТИП"
   ```

### Сохранение состояния:

Для сохранения `processed_ids` между запусками можно использовать:
- JSON файл
- База данных (SQLite, PostgreSQL)
- Redis для распределенных систем

## Безопасность

1. **Конфиденциальные данные:**
   - Хранятся в `.env` файле
   - Не коммитятся в репозиторий

2. **Обработка ошибок:**
   - Логирование всех операций
   - Graceful degradation при ошибках Telegram API
   - Retry логика для сетевых ошибок

3. **Rate limiting:**
   - Telegram API имеет лимиты на количество сообщений
   - Рекомендуется использовать задержки между отправками

## Производительность

1. **Оптимизации:**
   - Дедупликация предотвращает повторную обработку
   - Batch обработка писем
   - Асинхронная отправка в Telegram (можно добавить)

2. **Масштабирование:**
   - Для больших объемов можно использовать очереди (RabbitMQ, Redis)
   - Параллельная обработка писем
   - Распределенный мониторинг

