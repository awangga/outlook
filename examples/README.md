# Usage examples for outlook_parser

This folder contains small example scripts demonstrating common tasks
with the `outlook_parser` helpers (collecting, searching and sending
emails). Each example uses placeholder credentials — replace them with
real values before running.

## Files

- `collect_all_emails.py` — collect the last N emails, save JSON/CSV
- `collect_unread.py` — collect unread emails and print a short summary
- `collect_recent.py` — collect emails from the last 7 days
- `search_emails.py` — search emails by subject pattern
- `send_single.py` — send a single plain-text email
- `send_html.py` — send an HTML email
- `bulk_send.py` — bulk mailing example
- `forward.py` — forward emails that match a condition
- `combined_workflow.py` — gather stats and send an HTML report

## Run

1. Change to the project root: `cd /path/to/mail_check` (or into
   `outlook_parser`).
2. Ensure the package is importable from PYTHONPATH (usually run from
   the repo root).
3. Run an example, for instance:

```bash
python -m outlook_parser.examples.collect_all_emails
```

or directly:

```bash
python outlook_parser/examples/collect_all_emails.py
```

## Notes

- Examples contain placeholder credentials (e.g. `'your_email',
  'your_password'`) — replace with real credentials before running.
- Some examples read/write files (JSON/CSV) in the working directory.
```markdown
Usage examples for the `outlook_parser` module

Files:
- `collect_all_emails.py` — collect the last N emails, save JSON/CSV
- `collect_unread.py` — collect unread emails and print a short summary
- `collect_recent.py` — collect emails from the last 7 days
- `search_emails.py` — search emails by subject pattern
- `send_single.py` — send a single plain-text email
- `send_html.py` — send an HTML email
- `bulk_send.py` — bulk mailing example
- `forward.py` — forward emails that match a condition
- `combined_workflow.py` — gather stats and send an HTML report

Run:
1. Change to the project root: `cd /path/to/mail_check` (or into `outlook_parser`)
2. Ensure the package is importable from PYTHONPATH (usually run from the repo root)
3. Run an example, for instance:

```bash
python -m outlook_parser.examples.collect_all_emails
```

or directly:

```bash
python outlook_parser/examples/collect_all_emails.py
```

Notes:
- Examples contain placeholder credentials (e.g. `'your_email', 'your_password'`) — replace with real credentials before running.
- Some examples read/write files (JSON/CSV) in the working directory.

```
Примеры использования для модуля outlook_parser

Файлы:
- `collect_all_emails.py` — собрать последние N писем, сохранить JSON/CSV
- `collect_unread.py` — собрать непрочитанные письма и вывести краткую информацию
- `collect_recent.py` — собрать письма за последние 7 дней
- `search_emails.py` — поиск писем по шаблону темы
- `send_single.py` — отправка одного текстового письма
- `send_html.py` — отправка HTML-письма
- `bulk_send.py` — массовая рассылка
- `forward.py` — пересылка писем, найденных по условию
- `combined_workflow.py` — собрать статистику и отправить HTML-отчёт

Запуск:
1. Перейти в корень проекта: `cd /path/to/mail_check` (или в `outlook_parser`)
2. Убедиться, что пакеты доступны в PYTHONPATH (обычно запускать из корня проекта)
3. Запустить пример, например:

```bash
python -m outlook_parser.examples.collect_all_emails
```

или напрямую:

```bash
python outlook_parser/examples/collect_all_emails.py
```

Заметки:
- В примерах стоят заглушки для учётных данных (`'SamatovDC', 'your_password'`) — замените на реальные значения перед запуском.
- Некоторые примеры читают/пишут файлы (JSON/CSV) в рабочую директорию.
