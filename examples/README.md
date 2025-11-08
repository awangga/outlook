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
