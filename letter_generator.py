"""
letter_generator.py
Модуль генерации писем: замена плейсхолдеров и добавление приложений.
"""

import shutil
import math
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ─────────────────────────────────────────────
#  1. Вспомогательные функции
# ─────────────────────────────────────────────

def _set_run_font(run, font_name='Times New Roman', size_pt=12):
    run.font.name = font_name
    run.font.size = Pt(size_pt)


def _add_run(paragraph, text, bold=False, italic=False, size_pt=12):
    r = paragraph.add_run(text)
    _set_run_font(r)
    r.font.bold = bold
    r.font.italic = italic
    r.font.size = Pt(size_pt)
    return r


def _value(data: dict, key: str, default: str = '') -> str:
    value = data.get(key, default)
    if value is None:
        return default
    value = str(value).strip()
    return value if value else default


def _get_paragraph_full_text(paragraph):
    """Получить полный текст абзаца (объединяя все runs)."""
    return ''.join(run.text for run in paragraph.runs)


def _replace_in_paragraph(paragraph, replacements: dict):
    """
    Заменить плейсхолдеры в абзаце.
    Сначала собирает полный текст абзаца, затем применяет замены,
    записывает результат в первый run, остальные очищает.
    """
    full_text = _get_paragraph_full_text(paragraph)
    if not any(key in full_text for key in replacements):
        return False

    new_text = full_text
    for key, value in replacements.items():
        new_text = new_text.replace(key, str(value) if value is not None else '')

    # Записать в первый run, остальные обнулить
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ''
    return True


def _replace_in_table(table, replacements: dict):
    """Заменить плейсхолдеры во всех ячейках таблицы."""
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                _replace_in_paragraph(para, replacements)


def _replace_all(doc: Document, replacements: dict):
    """Заменить плейсхолдеры во всём документе (абзацы + таблицы)."""
    for para in doc.paragraphs:
        _replace_in_paragraph(para, replacements)
    for table in doc.tables:
        _replace_in_table(table, replacements)


# ─────────────────────────────────────────────
#  2. Работа с приложениями
# ─────────────────────────────────────────────

def _count_paragraphs_pages(text: str, chars_per_page: int = 2000) -> int:
    """
    Приблизительный подсчёт страниц на основе длины текста.
    ~2000 символов ≈ 1 страница А4 12pt Times New Roman.
    """
    count = max(1, math.ceil(len(text) / chars_per_page))
    return count


def _build_appendix_list_text(appendices: list) -> str:
    """
    Формирует строку для плейсхолдера {APPENDIX_LIST}.
    Если приложений нет — возвращает пустую строку.
    """
    if not appendices:
        return ''

    lines = ['Приложение:' if len(appendices) == 1 else 'Приложения:']
    for i, app in enumerate(appendices, 1):
        title = app.get('title', f'Приложение {i}')
        pages = _count_paragraphs_pages(app.get('body', ''))
        if len(appendices) == 1:
            lines.append(f'{title} на {pages} л.')
        else:
            lines.append(f'{i}. {title} на {pages} л.')
    return '\n'.join(lines)


def build_appendix_list_text(appendices: list) -> str:
    """Публичная обертка для формирования текста списка приложений."""
    return _build_appendix_list_text(appendices)


def _add_appendix_section(doc: Document, appendices: list):
    """
    Добавляет разделы приложений в конец документа.
    Каждое приложение начинается с новой страницы.
    """
    if not appendices:
        return

    for i, app in enumerate(appendices, 1):
        title = app.get('title', f'Приложение {i}')
        body = app.get('body', '')

        # Разрыв страницы перед каждым приложением
        p_break = doc.add_paragraph()
        p_break.paragraph_format.space_before = Pt(0)
        p_break.paragraph_format.space_after = Pt(0)
        run_break = p_break.add_run()
        br = OxmlElement('w:br')
        br.set(qn('w:type'), 'page')
        run_break._r.append(br)

        # Метка «Приложение» (или «Приложение N») справа
        if len(appendices) == 1:
            label = 'Приложение'
        else:
            label = f'Приложение {i}'

        p_label = doc.add_paragraph()
        p_label.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _add_run(p_label, label)

        # Заголовок по центру
        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(12)
        p_title.paragraph_format.space_after = Pt(12)
        _add_run(p_title, title, bold=True)

        # Тело приложения (каждый абзац отдельно)
        body_paragraphs = body.split('\n')
        for line in body_paragraphs:
            p_body = doc.add_paragraph()
            p_body.paragraph_format.first_line_indent = Cm(1.25)
            p_body.paragraph_format.space_after = Pt(6)
            _add_run(p_body, line)


# ─────────────────────────────────────────────
#  3. Главная функция генерации
# ─────────────────────────────────────────────

def generate_letter(template_path: str, output_path: str, data: dict, appendices: list = None):
    """
    Генерирует письмо на основе шаблона.

    :param template_path: Путь к файлу шаблона (.docx с плейсхолдерами)
    :param output_path:   Путь для сохранения результата
    :param data:          Словарь замен {'{PLACEHOLDER}': 'значение', ...}
    :param appendices:    Список приложений [{'title': ..., 'body': ...}, ...]
    """
    if appendices is None:
        appendices = []

    # Копируем шаблон
    shutil.copy2(template_path, output_path)
    doc = Document(output_path)

    # Формируем список приложений для вставки в текст письма
    appendix_list_text = _build_appendix_list_text(appendices)
    replacements = dict(data)
    replacements['{APPENDIX_LIST}'] = appendix_list_text

    # Заменяем все плейсхолдеры
    _replace_all(doc, replacements)

    # Добавляем разделы приложений в конец
    _add_appendix_section(doc, appendices)

    doc.save(output_path)
    return output_path


# ─────────────────────────────────────────────
#  4. Формирование словаря замен из формы
# ─────────────────────────────────────────────

def build_replacements(form_data: dict) -> dict:
    recipient_name = _value(form_data, 'recipient_name')
    greeting = _value(form_data, 'greeting')
    if not greeting:
        greeting = f'Уважаемый {recipient_name},'

    return {
        '{SENDER_ORG}':       _value(form_data, 'sender_org'),
        '{SENDER_SHORT}':     _value(form_data, 'sender_short', _value(form_data, 'sender_org')),
        '{SENDER_NAME}':      _value(form_data, 'sender_name'),
        '{SENDER_ADDRESS}':   _value(form_data, 'sender_address'),
        '{SENDER_CITY}':      _value(form_data, 'sender_city'),
        '{SENDER_PHONE}':     _value(form_data, 'sender_phone'),
        '{SENDER_FAX}':       _value(form_data, 'sender_fax'),
        '{SENDER_EMAIL}':     _value(form_data, 'sender_email'),
        '{SENDER_OKPO}':      _value(form_data, 'sender_okpo'),
        '{SENDER_OGRN}':      _value(form_data, 'sender_ogrn'),
        '{SENDER_INN}':       _value(form_data, 'sender_inn'),
        '{SENDER_KPP}':       _value(form_data, 'sender_kpp'),
        '{DATE}':             _value(form_data, 'date'),
        '{DOC_NUMBER}':       _value(form_data, 'doc_number'),
        '{REPLY_TO_NUMBER}':  _value(form_data, 'reply_to_number', '__________'),
        '{REPLY_TO_DATE}':    _value(form_data, 'reply_to_date', '_________'),
        '{RECIPIENT_POST}':   _value(form_data, 'recipient_post'),
        '{RECIPIENT_ORG}':    _value(form_data, 'recipient_org'),
        '{RECIPIENT_NAME}':   recipient_name,
        '{RECIPIENT_FAX}':    _value(form_data, 'recipient_fax'),
        '{LETTER_SUBJECT}':   _value(form_data, 'letter_subject'),
        '{LETTER_GREETING}':  greeting,
        '{LETTER_BODY}':      _value(form_data, 'letter_body'),
        '{SIGNER_POST}':      _value(form_data, 'signer_post'),
        '{SIGNER_NAME}':      _value(form_data, 'signer_name'),
        '{CONTACT_NAME}':     _value(form_data, 'contact_name'),
        '{CONTACT_PHONE}':    _value(form_data, 'contact_phone'),
    }
