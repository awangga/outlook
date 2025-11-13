# Интеграция Docling для парсинга вложений

## Описание

`outlook_parser` теперь поддерживает извлечение текста из вложений email с помощью библиотеки [Docling](https://github.com/docling-project/docling).

## Установка

Docling доступен как опциональная зависимость:

```bash
pip install 'outlook-parser[docling]'
```

Или установка отдельно:

```bash
pip install docling
```

## Поддерживаемые форматы

Docling поддерживает следующие типы вложений:

- **PDF** (`application/pdf`) - с поддержкой OCR для сканированных документов
- **DOCX** (`application/vnd.openxmlformats-officedocument.wordprocessingml.document`)
- **XLSX** (`application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`)
- **PPTX** (`application/vnd.openxmlformats-officedocument.presentationml.presentation`)
- **DOC, XLS, PPT** (старые форматы Microsoft Office)
- **HTML** (`text/html`)
- **Изображения** (`image/png`, `image/jpeg`, `image/tiff`) - с OCR

## Использование

### Базовое использование

```python
from mail_parser.email import MailCollector
from outlook_parser import config

collector = MailCollector(config.email_user, config.email_password)

# Получить письма с парсингом вложений
emails = collector.get_emails_since(
    days=7,
    parse_attachments=True  # Включить парсинг вложений
)

# Проверить извлечённый текст из вложений
for email in emails:
    for attachment in email.get('attachments', []):
        if attachment.get('text_extracted'):
            print(f"Файл: {attachment['filename']}")
            print(f"Текст: {attachment['extracted_text'][:200]}...")
```

### Прямое использование парсера вложений

```python
from mail_parser.parsing.attachment_parser import (
    parse_attachment_with_docling,
    extract_attachment_text,
    is_docling_supported
)

# Проверить поддержку типа файла
if is_docling_supported('application/pdf'):
    # Извлечь текст из вложения
    result = parse_attachment_with_docling(
        attachment_data=pdf_bytes,
        filename='document.pdf',
        content_type='application/pdf',
        max_text_length=10000  # Ограничение длины текста
    )
    
    if result['success']:
        print(f"Текст извлечён: {result['text']}")
        print(f"Метаданные: {result['metadata']}")
    else:
        print(f"Ошибка: {result['error']}")
```

### Удобная функция

```python
from mail_parser.parsing.attachment_parser import extract_attachment_text

# Простое извлечение текста
text = extract_attachment_text(
    attachment_data=file_bytes,
    filename='report.pdf',
    content_type='application/pdf',
    use_docling=True,
    max_text_length=5000
)

if text:
    print(f"Извлечённый текст: {text}")
```

## Структура данных вложения

После парсинга вложение содержит дополнительные поля:

```python
{
    'filename': 'report.pdf',
    'content_type': 'application/pdf',
    'size_bytes': 12345,
    'is_inline': False,
    'text_extracted': True,  # Успешно извлечён текст
    'extracted_text': '...текст из документа...',  # Извлечённый текст
    'metadata': {
        'pages': 5,  # Количество страниц (для PDF)
        'has_tables': True  # Есть ли таблицы
    }
}
```

## Параметры методов

Все методы получения email поддерживают параметр `parse_attachments`:

- `get_all_emails(..., parse_attachments=True)`
- `get_emails_since(..., parse_attachments=True)`
- `search_emails(..., parse_attachments=True)`

## Ограничения

1. **Производительность**: Парсинг больших документов может быть медленным
2. **Память**: Большие файлы загружаются в память
3. **Размер текста**: По умолчанию ограничен до 10KB на вложение (настраивается)

## Примеры

См. `examples/parse_attachments.py` для полного примера использования.

## Дополнительная информация

- [Документация Docling](https://docling-project.github.io/docling/)
- [GitHub репозиторий](https://github.com/docling-project/docling)

