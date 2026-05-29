"""
app.py — Flask-приложение для генерации деловых писем в форматах DOCX и PDF.
"""

import os
import uuid
import glob
import time
from flask import (Flask, render_template, request,
                   send_file, jsonify, abort)
from letter_generator import generate_letter, build_replacements
from pdf_generator import generate_pdf_letter

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16 MB

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, 'template.docx')
OUTPUT_DIR = os.path.join(BASE_DIR, 'generated')
os.makedirs(OUTPUT_DIR, exist_ok=True)

DOWNLOAD_META = {
    '.docx': {
        'download_name': 'Письмо.docx',
        'mimetype': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    },
    '.pdf': {
        'download_name': 'Письмо.pdf',
        'mimetype': 'application/pdf',
    },
}


# ─────────────────────────────────────────────
#  Очистка старых файлов (старше 1 часа)
# ─────────────────────────────────────────────
def cleanup_old_files():
    now = time.time()
    for pattern in ('*.docx', '*.pdf'):
        for f in glob.glob(os.path.join(OUTPUT_DIR, pattern)):
            if os.path.getmtime(f) < now - 3600:
                try:
                    os.remove(f)
                except OSError:
                    pass


def validate_form(form):
    """Проверить данные формы и вернуть текст ошибки либо None."""
    if not isinstance(form, dict):
        return 'Неверный формат данных'

    required = [
        'sender_org', 'date',
        'recipient_post', 'recipient_org', 'recipient_name',
        'letter_subject', 'letter_body',
        'signer_post', 'signer_name',
    ]
    missing = [f for f in required if not str(form.get(f, '')).strip()]
    if not missing:
        return None

    labels = {
        'sender_org':       'Организация отправителя',
        'date':             'Дата письма',
        'recipient_post':   'Должность адресата',
        'recipient_org':    'Организация адресата',
        'recipient_name':   'ФИО адресата',
        'letter_subject':   'Тема письма',
        'letter_body':      'Текст письма',
        'signer_post':      'Должность подписанта',
        'signer_name':      'ФИО подписанта',
    }
    return 'Не заполнены обязательные поля: ' + \
        ', '.join(labels.get(f, f) for f in missing)


def normalize_appendices(form):
    appendices = form.get('appendices', [])
    if not isinstance(appendices, list):
        return []

    return [
        a for a in appendices
        if isinstance(a, dict)
        if str(a.get('title', '')).strip() or str(a.get('body', '')).strip()
    ]


def make_output_filename(output_format):
    return f"letter_{uuid.uuid4().hex[:8]}.{output_format}"


def get_download_meta(filename):
    _, ext = os.path.splitext(filename)
    return DOWNLOAD_META.get(ext.lower())


# ─────────────────────────────────────────────
#  Маршруты
# ─────────────────────────────────────────────

@app.route('/')
def index():
    return render_template('index.html')


@app.route('/generate', methods=['POST'])
def generate():
    """Принять данные формы, сгенерировать DOCX/PDF и вернуть для скачивания."""
    cleanup_old_files()

    try:
        form = request.get_json(force=True)
    except Exception:
        return jsonify({'error': 'Неверный формат данных'}), 400

    validation_error = validate_form(form)
    if validation_error:
        return jsonify({'error': validation_error}), 400

    output_format = str(form.get('output_format', 'docx')).lower()
    if output_format not in ('docx', 'pdf'):
        return jsonify({'error': 'Неверный формат файла'}), 400

    # Проверяем шаблон
    if output_format == 'docx' and not os.path.exists(TEMPLATE_PATH):
        return jsonify({'error': 'Файл шаблона template.docx не найден. '
                                 'Запустите create_template.py'}), 500

    # Приложения из формы
    appendices = normalize_appendices(form)

    # Генерируем уникальное имя файла
    filename = make_output_filename(output_format)
    output_path = os.path.join(OUTPUT_DIR, filename)

    try:
        if output_format == 'pdf':
            generate_pdf_letter(output_path, form, appendices)
        else:
            replacements = build_replacements(form)
            generate_letter(TEMPLATE_PATH, output_path, replacements, appendices)
    except Exception as e:
        return jsonify({'error': f'Ошибка генерации документа: {str(e)}'}), 500

    return jsonify({'filename': filename, 'success': True})


@app.route('/download/<filename>')
def download(filename):
    """Скачать сгенерированный файл."""
    # Безопасность: только имя файла, никаких путей
    safe_name = os.path.basename(filename)
    meta = get_download_meta(safe_name)
    if not safe_name.startswith('letter_') or not meta:
        abort(404)

    path = os.path.join(OUTPUT_DIR, safe_name)
    if not os.path.exists(path):
        abort(404)

    return send_file(
        path,
        as_attachment=True,
        download_name=meta['download_name'],
        mimetype=meta['mimetype']
    )


if __name__ == '__main__':
    # Убеждаемся, что шаблон существует
    if not os.path.exists(TEMPLATE_PATH):
        print("⚠️  Шаблон не найден. Создаю template.docx...")
        import create_template
        create_template.create_template(TEMPLATE_PATH)

    port = int(os.environ.get('PORT', 8079))
    print(f"🚀 Сервер запущен: http://127.0.0.1:{port}")
    app.run(debug=True, host='0.0.0.0', port=port)
