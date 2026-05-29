# Генератор деловых писем DOCX

Веб-приложение на Python + Flask для генерации деловых писем в форматах `.docx` и `.pdf`.
Пользователь заполняет форму в браузере, сервер подставляет данные в `template.docx`,
добавляет приложения, показывает предпросмотр и отдает готовый файл для скачивания.

## Структура

```text
letter-generator/
├── app.py                 # Flask-сервер и маршруты
├── letter_generator.py    # Замена плейсхолдеров и добавление приложений
├── pdf_generator.py       # Генерация PDF-версии письма
├── create_template.py     # Создание шаблона template.docx
├── template.docx          # DOCX-шаблон письма
├── requirements.txt       # Зависимости Python
├── generated/             # Временные готовые письма
└── templates/
    └── index.html         # Веб-форма
```

## Быстрый запуск

В этом проекте уже создано рабочее окружение `.venv` и установлены зависимости.

```bash
cd /Users/dmitry/Desktop/филп/letter-generator
source .venv/bin/activate
python app.py
```

Откройте в браузере:

```text
http://127.0.0.1:8079
```

## Если окружение нужно пересоздать

```bash
cd /Users/dmitry/Desktop/филп/letter-generator
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python create_template.py
python app.py
```

## Как пользоваться

1. Заполните обязательные поля формы.
2. При необходимости добавьте приложения.
3. Проверьте вид письма в блоке предпросмотра.
4. Нажмите `Скачать DOCX` или `Скачать PDF`.
5. Готовый файл скачается как `Письмо.docx` или `Письмо.pdf`.

## Основные плейсхолдеры

| Плейсхолдер | Что подставляется |
|---|---|
| `{SENDER_ORG}` | Полное название отправителя |
| `{SENDER_SHORT}` | Краткое название отправителя |
| `{SENDER_NAME}` | Контакт или подразделение отправителя |
| `{SENDER_ADDRESS}` | Адрес отправителя |
| `{SENDER_CITY}` | Город отправителя |
| `{SENDER_PHONE}` | Телефон отправителя |
| `{SENDER_FAX}` | Факс отправителя |
| `{SENDER_EMAIL}` | E-mail отправителя |
| `{SENDER_OKPO}` | ОКПО |
| `{SENDER_OGRN}` | ОГРН |
| `{SENDER_INN}` | ИНН |
| `{SENDER_KPP}` | КПП |
| `{DATE}` | Дата письма |
| `{DOC_NUMBER}` | Исходящий номер |
| `{REPLY_TO_NUMBER}` | Номер входящего письма |
| `{REPLY_TO_DATE}` | Дата входящего письма |
| `{RECIPIENT_POST}` | Должность адресата |
| `{RECIPIENT_ORG}` | Организация адресата |
| `{RECIPIENT_NAME}` | ФИО адресата |
| `{RECIPIENT_FAX}` | Факс адресата |
| `{LETTER_SUBJECT}` | Тема письма |
| `{LETTER_GREETING}` | Приветствие |
| `{LETTER_BODY}` | Текст письма |
| `{APPENDIX_LIST}` | Список приложений |
| `{SIGNER_POST}` | Должность подписанта |
| `{SIGNER_NAME}` | ФИО подписанта |
| `{CONTACT_NAME}` | Исполнитель |
| `{CONTACT_PHONE}` | Телефон исполнителя |

## Возможные проблемы

| Проблема | Решение |
|---|---|
| `ModuleNotFoundError: flask` | Запускается не тот Python. Выполните `source .venv/bin/activate`, затем `python app.py`, или запустите напрямую: `.venv/bin/python app.py` |
| Ошибка `lxml` в старом `venv` | Используйте новое окружение `.venv` |
| `template.docx не найден` | Выполните `python create_template.py` |
| Порт `8079` занят | Запустите так: `PORT=8000 python app.py` |

## Подготовка к Git

В репозиторий должны попадать только исходники, шаблон и документация.
Виртуальные окружения, временные DOCX-файлы, кеши Python и локальные файлы macOS
скрыты через `.gitignore`.

```bash
git init
git add .
git status
git commit -m "Initial letter generator"
```

После создания репозитория на GitHub:

```bash
git branch -M main
git remote add origin https://github.com/USER/REPO.git
git push -u origin main
```
