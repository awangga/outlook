# Текущая структура

```
mail_parser/
├── __init__.py                    # Главный модуль с реэкспортами
├── email/                         # Основные email операции
│   ├── __init__.py
│   ├── client.py                 # Низкоуровневый IMAP/SMTP клиент
│   ├── collector.py              # Сбор и парсинг email
│   └── sender.py                 # Отправка email
├── parsing/                       # Парсинг и извлечение данных
│   ├── __init__.py
│   └── html_extractor.py         # Извлечение текста из HTML
├── forwarding/                    # Пересылка в Telegram
│   ├── __init__.py
│   ├── telegram_client.py        # Клиент Telegram Bot API
│   ├── email_classifier.py       # Классификация email
│   └── email_monitor.py          # Мониторинг и пересылка
├── utils/                         # Общие утилиты
│   ├── __init__.py
│   ├── logger.py                 # Логирование (переместить из корня)
│   ├── date_utils.py             # Утилиты для работы с датами
│   └── mime_utils.py             # Утилиты для MIME декодирования
├── types/                         # Типы данных и модели
│   ├── __init__.py
│   └── email_types.py            # EmailType enum и другие типы
└── exceptions.py                   # Кастомные исключения
```