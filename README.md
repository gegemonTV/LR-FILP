# Docx Placeholder Replacer

Простой GUI-инструмент на Python для подстановки плейсхолдеров в .docx шаблоне.

Требования:

```bash
pip install -r requirements.txt
```

Запуск:

```bash
python app.py
```

Как пользоваться:
- Нажмите `Create sample template`, чтобы сгенерировать пример шаблона с плейсхолдерами.
- Или укажите свой `.docx` шаблон (в нём должны быть плейсхолдеры вида `{RECIPIENT_NAME}`, `{RECIPIENT_POST}`, `{LETTER_SUBJECT}`, `{LETTER_BODY}`).
- Заполните поля и нажмите `Generate document`.

Итоговый файл можно открыть в Microsoft Word для проверки корректности замены.
