"""
pdf_generator.py
Генерация PDF-версии письма из тех же данных формы, что и DOCX.
"""

import os
from html import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    HRFlowable,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from letter_generator import build_appendix_list_text


FONT_PATHS = {
    'normal': [
        '/System/Library/Fonts/Supplemental/Times New Roman.ttf',
        '/Library/Fonts/Times New Roman.ttf',
        '/System/Library/Fonts/Supplemental/Arial Unicode.ttf',
        '/Library/Fonts/Arial Unicode.ttf',
    ],
    'bold': [
        '/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf',
        '/Library/Fonts/Times New Roman Bold.ttf',
        '/System/Library/Fonts/Supplemental/Arial Bold.ttf',
    ],
    'italic': [
        '/System/Library/Fonts/Supplemental/Times New Roman Italic.ttf',
        '/Library/Fonts/Times New Roman Italic.ttf',
        '/System/Library/Fonts/Supplemental/Arial Italic.ttf',
    ],
}


def _first_existing(paths):
    for path in paths:
        if os.path.exists(path):
            return path
    return None


def _register_fonts():
    regular_path = _first_existing(FONT_PATHS['normal'])
    if not regular_path:
        return {
            'normal': 'Helvetica',
            'bold': 'Helvetica-Bold',
            'italic': 'Helvetica-Oblique',
        }

    fonts = {
        'normal': 'LetterTimes',
        'bold': 'LetterTimes-Bold',
        'italic': 'LetterTimes-Italic',
    }
    pdfmetrics.registerFont(TTFont(fonts['normal'], regular_path))

    bold_path = _first_existing(FONT_PATHS['bold'])
    italic_path = _first_existing(FONT_PATHS['italic'])

    if bold_path:
        pdfmetrics.registerFont(TTFont(fonts['bold'], bold_path))
    else:
        fonts['bold'] = fonts['normal']

    if italic_path:
        pdfmetrics.registerFont(TTFont(fonts['italic'], italic_path))
    else:
        fonts['italic'] = fonts['normal']

    return fonts


FONTS = _register_fonts()


def _value(data: dict, key: str, default: str = '') -> str:
    value = data.get(key, default)
    if value is None:
        return default
    value = str(value).strip()
    return value if value else default


def _xml(text: str) -> str:
    return escape(str(text or '')).replace('\n', '<br/>')


def _line(label: str, value: str) -> str:
    value = str(value or '').strip()
    return f'{label}{value}' if value else ''


def _inn_kpp_line(form_data: dict) -> str:
    inn = _value(form_data, 'sender_inn')
    kpp = _value(form_data, 'sender_kpp')
    if inn and kpp:
        return f'ИНН {inn} / КПП {kpp}'
    if inn:
        return f'ИНН {inn}'
    if kpp:
        return f'КПП {kpp}'
    return ''


def _paragraphs(lines, style):
    return [Paragraph(_xml(line), style) for line in lines if str(line).strip()]


def _styles():
    return {
        'normal': ParagraphStyle(
            'LetterNormal',
            fontName=FONTS['normal'],
            fontSize=12,
            leading=15,
            alignment=TA_LEFT,
            spaceAfter=0,
        ),
        'small': ParagraphStyle(
            'LetterSmall',
            fontName=FONTS['normal'],
            fontSize=10,
            leading=12,
            alignment=TA_LEFT,
            spaceAfter=0,
        ),
        'title': ParagraphStyle(
            'LetterTitle',
            fontName=FONTS['bold'],
            fontSize=16,
            leading=19,
            alignment=TA_CENTER,
            spaceAfter=8,
        ),
        'center': ParagraphStyle(
            'LetterCenter',
            fontName=FONTS['normal'],
            fontSize=12,
            leading=15,
            alignment=TA_CENTER,
            spaceAfter=6,
        ),
        'right': ParagraphStyle(
            'LetterRight',
            fontName=FONTS['normal'],
            fontSize=12,
            leading=15,
            alignment=TA_RIGHT,
            spaceAfter=0,
        ),
        'body': ParagraphStyle(
            'LetterBody',
            fontName=FONTS['normal'],
            fontSize=12,
            leading=16,
            alignment=TA_JUSTIFY,
            firstLineIndent=1.25 * cm,
            spaceAfter=6,
        ),
        'bold_center': ParagraphStyle(
            'LetterBoldCenter',
            fontName=FONTS['bold'],
            fontSize=12,
            leading=15,
            alignment=TA_CENTER,
            spaceBefore=12,
            spaceAfter=12,
        ),
        'italic_center': ParagraphStyle(
            'LetterItalicCenter',
            fontName=FONTS['italic'],
            fontSize=12,
            leading=15,
            alignment=TA_CENTER,
            spaceAfter=0,
        ),
    }


def _split_body(text: str):
    lines = str(text or '').split('\n')
    return lines if lines else ['']


def generate_pdf_letter(output_path: str, form_data: dict, appendices: list = None):
    """Создает PDF-файл письма и возвращает путь к нему."""
    appendices = appendices or []
    styles = _styles()
    story = []

    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=2.5 * cm,
        rightMargin=1.5 * cm,
        topMargin=1.5 * cm,
        bottomMargin=2.0 * cm,
        title='Письмо',
        author=_value(form_data, 'sender_org'),
    )

    sender_short = _value(
        form_data,
        'sender_short',
        _value(form_data, 'sender_org'),
    )
    story.append(Paragraph(_xml(sender_short), styles['title']))

    sender_lines = [
        _value(form_data, 'sender_org'),
        _value(form_data, 'sender_name'),
        _value(form_data, 'sender_address'),
        _value(form_data, 'sender_city'),
        _line('тел. ', _value(form_data, 'sender_phone')),
        _line('факс ', _value(form_data, 'sender_fax')),
        _line('E-mail: ', _value(form_data, 'sender_email')),
        _line('ОКПО ', _value(form_data, 'sender_okpo')),
        _line('ОГРН ', _value(form_data, 'sender_ogrn')),
        _inn_kpp_line(form_data),
    ]
    recipient_lines = [
        _value(form_data, 'recipient_post'),
        _value(form_data, 'recipient_org'),
        _value(form_data, 'recipient_name'),
        _line('факс ', _value(form_data, 'recipient_fax')),
    ]

    header_table = Table(
        [[_paragraphs(sender_lines, styles['small']),
          _paragraphs(recipient_lines, styles['normal'])]],
        colWidths=[9.5 * cm, 7.5 * cm],
        hAlign='LEFT',
    )
    header_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    story.append(header_table)
    story.append(Spacer(1, 8))
    story.append(HRFlowable(width='100%', thickness=0.75, color=colors.black))
    story.append(Spacer(1, 8))

    date_number = Table(
        [[
            Paragraph(_xml(_value(form_data, 'date')), styles['normal']),
            Paragraph(_xml('№ ' + _value(form_data, 'doc_number')), styles['normal']),
        ]],
        colWidths=[7.5 * cm, 9.5 * cm],
        hAlign='LEFT',
    )
    date_number.setStyle(TableStyle([
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    story.append(date_number)

    reply_line = 'На № {} от {}'.format(
        _value(form_data, 'reply_to_number', '__________'),
        _value(form_data, 'reply_to_date', '_________'),
    )
    story.append(Paragraph(_xml(reply_line), styles['normal']))
    story.append(Spacer(1, 12))

    story.append(Paragraph(_xml(_value(form_data, 'letter_subject')), styles['normal']))
    story.append(Spacer(1, 6))

    greeting = _value(form_data, 'greeting')
    if not greeting:
        greeting = f"Уважаемый {_value(form_data, 'recipient_name')},"
    story.append(Paragraph(_xml(greeting), styles['center']))

    for line in _split_body(_value(form_data, 'letter_body')):
        if line.strip():
            story.append(Paragraph(_xml(line), styles['body']))
        else:
            story.append(Spacer(1, 8))

    appendix_list = build_appendix_list_text(appendices)
    if appendix_list:
        story.append(Spacer(1, 6))
        story.append(Paragraph(_xml(appendix_list), styles['normal']))

    story.append(Spacer(1, 18))
    signature = Table(
        [[
            Paragraph(_xml(_value(form_data, 'signer_post')), styles['normal']),
            Paragraph('Подпись', styles['italic_center']),
            Paragraph(_xml(_value(form_data, 'signer_name')), styles['right']),
        ]],
        colWidths=[6.0 * cm, 4.0 * cm, 7.0 * cm],
        hAlign='LEFT',
    )
    signature.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    story.append(signature)

    contact_name = _value(form_data, 'contact_name')
    contact_phone = _value(form_data, 'contact_phone')
    if contact_name or contact_phone:
        story.append(Spacer(1, 18))
        if contact_name:
            story.append(Paragraph(_xml(contact_name), styles['normal']))
        if contact_phone:
            story.append(Paragraph(_xml(contact_phone), styles['normal']))

    for index, appendix in enumerate(appendices, 1):
        story.append(PageBreak())
        label = 'Приложение' if len(appendices) == 1 else f'Приложение {index}'
        story.append(Paragraph(_xml(label), styles['right']))
        story.append(Paragraph(_xml(_value(appendix, 'title', label)), styles['bold_center']))
        for line in _split_body(_value(appendix, 'body')):
            if line.strip():
                story.append(Paragraph(_xml(line), styles['body']))
            else:
                story.append(Spacer(1, 8))

    doc.build(story)
    return output_path
