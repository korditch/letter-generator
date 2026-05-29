"""
Скрипт для создания шаблона письма DOCX с плейсхолдерами.
Структура соответствует образцу письма АКБ "Инексбанк".
"""

import os
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def add_run(paragraph, text, font_size=12, bold=False, italic=False):
    run = paragraph.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    return run


def remove_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')
    for edge in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        el = OxmlElement(f'w:{edge}')
        el.set(qn('w:val'), 'none')
        el.set(qn('w:sz'), '0')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), 'auto')
        tblBorders.append(el)
    tblPr.append(tblBorders)


def remove_cell_borders(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('top', 'start', 'bottom', 'end', 'insideH', 'insideV'):
        el = OxmlElement('w:' + edge)
        el.set(qn('w:val'), 'none')
        el.set(qn('w:sz'), '0')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), 'auto')
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_cell_width(cell, width_cm):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = OxmlElement('w:tcW')
    tcW.set(qn('w:w'), str(int(width_cm * 567)))
    tcW.set(qn('w:type'), 'dxa')
    tcPr.append(tcW)


def add_horizontal_line(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.space_before = Pt(4)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '000000')
    pBdr.append(bottom)
    pPr.append(pBdr)


def blank(doc, before=0, after=0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    return p


BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def create_template(output_path=None):
    if output_path is None:
        output_path = os.path.join(BASE_DIR, 'template.docx')

    doc = Document()

    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21.0)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(2.0)

    # ── Логотип / аббревиатура по центру ──
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(0)
    p_logo.paragraph_format.space_after = Pt(4)
    add_run(p_logo, '{SENDER_SHORT}', font_size=16, bold=True)

    # ── Шапка: 2 колонки (отправитель | адресат) ──
    header_table = doc.add_table(rows=1, cols=2)
    header_table.alignment = WD_TABLE_ALIGNMENT.LEFT
    remove_table_borders(header_table)

    row = header_table.rows[0]
    cell_left  = row.cells[0]
    cell_right = row.cells[1]
    remove_cell_borders(cell_left)
    remove_cell_borders(cell_right)
    set_cell_width(cell_left,  9.5)
    set_cell_width(cell_right, 7.5)

    # Левая: отправитель
    p = cell_left.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    add_run(p, '{SENDER_ORG}')

    for text in ['{SENDER_NAME}', '{SENDER_ADDRESS}', '{SENDER_CITY}',
                 'тел. {SENDER_PHONE}', 'факс {SENDER_FAX}', 'E-mail: {SENDER_EMAIL}',
                 'ОКПО {SENDER_OKPO}', 'ОГРН {SENDER_OGRN}',
                 'ИНН {SENDER_INN} / КПП {SENDER_KPP}']:
        p = cell_left.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        add_run(p, text)

    # Правая: адресат
    p = cell_right.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    add_run(p, '{RECIPIENT_POST}')

    for text in ['{RECIPIENT_ORG}', '{RECIPIENT_NAME}', 'факс {RECIPIENT_FAX}']:
        p = cell_right.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        add_run(p, text)

    # ── Горизонтальная линия ──
    add_horizontal_line(doc)

    # ── Дата и номер ──
    p_date = doc.add_paragraph()
    p_date.paragraph_format.space_before = Pt(6)
    p_date.paragraph_format.space_after = Pt(0)
    add_run(p_date, '{DATE}')
    add_run(p_date, '\t\t')
    add_run(p_date, '№ {DOC_NUMBER}')

    p_reply = doc.add_paragraph()
    p_reply.paragraph_format.space_before = Pt(0)
    p_reply.paragraph_format.space_after = Pt(0)
    add_run(p_reply, 'На № {REPLY_TO_NUMBER} от {REPLY_TO_DATE}')

    # ── Тема письма ──
    blank(doc, before=12)
    p_subject = doc.add_paragraph()
    p_subject.paragraph_format.space_before = Pt(0)
    p_subject.paragraph_format.space_after = Pt(0)
    add_run(p_subject, '{LETTER_SUBJECT}')

    # ── Приветствие по центру ──
    blank(doc, before=6)
    p_greeting = doc.add_paragraph()
    p_greeting.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_greeting.paragraph_format.space_before = Pt(0)
    p_greeting.paragraph_format.space_after = Pt(6)
    add_run(p_greeting, '{LETTER_GREETING}')

    # ── Тело письма ──
    p_body = doc.add_paragraph()
    p_body.paragraph_format.first_line_indent = Cm(1.25)
    p_body.paragraph_format.space_before = Pt(0)
    p_body.paragraph_format.space_after = Pt(0)
    p_body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    add_run(p_body, '{LETTER_BODY}')

    # ── Список приложений ──
    p_app = doc.add_paragraph()
    p_app.paragraph_format.space_before = Pt(6)
    p_app.paragraph_format.space_after = Pt(0)
    add_run(p_app, '{APPENDIX_LIST}')

    # ── Подпись: 3 колонки ──
    blank(doc, before=12)
    sign_table = doc.add_table(rows=1, cols=3)
    sign_table.alignment = WD_TABLE_ALIGNMENT.LEFT
    remove_table_borders(sign_table)

    sign_row = sign_table.rows[0]
    s_left  = sign_row.cells[0]
    s_mid   = sign_row.cells[1]
    s_right = sign_row.cells[2]
    remove_cell_borders(s_left)
    remove_cell_borders(s_mid)
    remove_cell_borders(s_right)
    set_cell_width(s_left,  6.0)
    set_cell_width(s_mid,   4.0)
    set_cell_width(s_right, 7.0)

    p_sp = s_left.paragraphs[0]
    p_sp.paragraph_format.space_after = Pt(0)
    add_run(p_sp, '{SIGNER_POST}')

    p_sm = s_mid.paragraphs[0]
    p_sm.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sm.paragraph_format.space_after = Pt(0)
    add_run(p_sm, 'Подпись', italic=True)

    p_sr = s_right.paragraphs[0]
    p_sr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sr.paragraph_format.space_after = Pt(0)
    add_run(p_sr, '{SIGNER_NAME}')

    # ── Контактное лицо ──
    blank(doc, before=12)
    p_cn = doc.add_paragraph()
    p_cn.paragraph_format.space_before = Pt(0)
    p_cn.paragraph_format.space_after = Pt(0)
    add_run(p_cn, '{CONTACT_NAME}')

    p_cp = doc.add_paragraph()
    p_cp.paragraph_format.space_before = Pt(0)
    p_cp.paragraph_format.space_after = Pt(0)
    add_run(p_cp, '{CONTACT_PHONE}')

    doc.save(output_path)
    print(f'✅ Шаблон создан: {output_path}')


if __name__ == '__main__':
    create_template()
