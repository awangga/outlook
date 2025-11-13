# Примеры писем SQL Server Job System

## Поддерживаемые форматы

Классификатор настроен для распознавания писем от SQL Server Job System.

### Пример 1: Стандартный формат SQL Server

**Тема:**
```
[The job failed.] SQL Server Job System: 'staging_Load_Estaff_v2' completed on \\MGUU-DWH1P.
```

**Тело письма:**
```
JOB RUN:        'staging_Load_Estaff_v2' was run on 12.11.2025 at 4:00:00

DURATION:       0 hours, 13 minutes, 37 seconds

STATUS:  Failed

MESSAGES:       The job failed.  The Job was invoked by Schedule 15 (everyday Estaff).  The last step to run was step 8 (SSIS_ProcessTabular_Podbor_Tables).
```

**Результат:** ✅ Классифицируется как `JOB_ERROR`

### Признаки, по которым определяется ошибка:

1. **В теме письма:**
   - `[The job failed.]` - тег в квадратных скобках
   - `SQL Server Job System` - индикатор системы
   - Паттерны: `the job failed`, `job.*failed`, `failed.*job`

2. **В теле письма:**
   - `STATUS: Failed` или `STATUS:  Failed` (с пробелами)
   - `The job failed` - текст в сообщении
   - Любые теги из списка job_error_tags

## Настройка классификатора

### Использование по умолчанию

Классификатор уже настроен для распознавания SQL Server писем:

```python
from mail_parser.forwarding import EmailClassifier

# Использует все дефолтные паттерны, включая SQL Server
classifier = EmailClassifier()
```

### Кастомная настройка

Если нужно добавить дополнительные паттерны:

```python
classifier = EmailClassifier(
    job_error_tags=[
        "[The job failed.]",  # SQL Server формат
        "[ERROR]",
        "[FAILED]",
        # ... другие теги
    ],
    job_error_patterns=[
        r"(?i)\[the job failed",  # SQL Server с квадратными скобками
        r"(?i)sql server job system",  # Индикатор SQL Server
        r"(?i)status:\s*failed",  # STATUS: Failed в теле
        # ... другие паттерны
    ]
)
```

## Тестирование

Для тестирования классификации можно использовать:

```python
from mail_parser.forwarding import EmailClassifier, EmailType

classifier = EmailClassifier()

# Тестовое письмо
test_email = {
    "subject": "[The job failed.] SQL Server Job System: 'staging_Load_Estaff_v2' completed on \\\\MGUU-DWH1P.",
    "body": """
JOB RUN:        'staging_Load_Estaff_v2' was run on 12.11.2025 at 4:00:00
DURATION:       0 hours, 13 minutes, 37 seconds
STATUS:  Failed
MESSAGES:       The job failed.
"""
}

result = classifier.classify(test_email)
assert result == EmailType.JOB_ERROR
print(f"✅ Классифицировано как: {result.value}")
```

## Поддерживаемые паттерны

### Теги в теме/теле:
- `[The job failed.]`
- `[The job failed]`
- `THE JOB FAILED`
- `[ERROR]`, `[FAILED]`, `[FAILURE]`
- `[JOB_ERROR]`, `[JOB_FAILED]`

### Regex паттерны:
- `(?i)the job failed` - "the job failed" в любом регистре
- `(?i)\[the job failed` - с квадратными скобками
- `(?i)sql server job system` - индикатор SQL Server
- `(?i)status:\s*failed` - "STATUS: Failed" в теле письма
- `(?i)status:\s+failed` - "STATUS:  Failed" (с дополнительными пробелами)
- `(?i)job.*failed` - "job" и "failed" в любом порядке
- `(?i)failed.*job` - "failed" и "job" в любом порядке

## Важные замечания

1. **Регистр не важен** - все проверки case-insensitive
2. **Проверка тела письма** - если тема не содержит явных признаков, проверяется тело
3. **Приоритет** - сначала проверяются теги, потом паттерны
4. **SQL Server специфика** - специально добавлена поддержка формата `[The job failed.]`

## Примеры успешной классификации

✅ **Определяется как JOB_ERROR:**
- `[The job failed.] SQL Server Job System: ...`
- `SQL Server Job System: 'job_name' completed` + `STATUS: Failed` в теле
- `[FAILED] Job execution error`
- `ERROR: Job processing failed`
- `The job failed. Status: Failed`

❌ **НЕ определяется как JOB_ERROR:**
- `SQL Server Job System: 'job_name' completed` + `STATUS: Succeeded` в теле
- `[INFO] Job completed successfully`
- Обычные операционные письма без признаков ошибок

