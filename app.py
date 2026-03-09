import os
import uuid
import json
import base64
import httpx
from flask import Flask, request, jsonify, send_file, render_template
from werkzeug.utils import secure_filename
import pdfplumber
import pytesseract
from pdf2image import convert_from_path
from PIL import Image
import img2pdf
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 20 * 1024 * 1024  # 20MB max
UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), 'uploads')
OUTPUT_FOLDER = os.path.join(os.path.dirname(__file__), 'outputs')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

ALLOWED_EXTENSIONS = {'pdf', 'png', 'jpg', 'jpeg'}

LANG_CONFIGS = {
    'latin':    {'tesseract': 'eng+srp_latn', 'label': 'Latin / English'},
    'cyrillic': {'tesseract': 'rus+srp',      'label': 'Cyrillic (SR/RU)'},
    'both':     {'tesseract': 'eng+srp_latn+rus+srp', 'label': 'Latin + Cyrillic'},
}


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def png_to_pdf(image_path):
    pdf_path = image_path.rsplit('.', 1)[0] + '_converted.pdf'
    with open(pdf_path, 'wb') as f:
        f.write(img2pdf.convert(image_path))
    return pdf_path


def extract_tables_pdfplumber(pdf_path):
    tables = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_tables = page.extract_tables()
            for tbl in page_tables:
                if tbl:
                    tables.append(tbl)
    return tables


def extract_tables_ocr(pdf_path, lang='eng+srp_latn+rus+srp'):
    images = convert_from_path(pdf_path, dpi=300)
    all_tables = []
    for img in images:
        custom_config = r'--psm 6'
        tsv_data = pytesseract.image_to_data(img, lang=lang, config=custom_config, output_type=pytesseract.Output.DICT)
        table = parse_tsv_to_table(tsv_data)
        if table:
            all_tables.append(table)
    return all_tables


def parse_tsv_to_table(tsv):
    words = []
    for i in range(len(tsv['text'])):
        text = tsv['text'][i].strip()
        if not text or int(tsv['conf'][i]) < 30:
            continue
        words.append({
            'text': text,
            'left': tsv['left'][i],
            'top': tsv['top'][i],
            'width': tsv['width'][i],
            'height': tsv['height'][i],
        })

    if not words:
        return []

    words.sort(key=lambda w: w['top'])
    row_threshold = max(w['height'] for w in words) * 0.6

    rows = []
    current_row = [words[0]]
    for w in words[1:]:
        if abs(w['top'] - current_row[0]['top']) <= row_threshold:
            current_row.append(w)
        else:
            rows.append(sorted(current_row, key=lambda x: x['left']))
            current_row = [w]
    if current_row:
        rows.append(sorted(current_row, key=lambda x: x['left']))

    if not rows:
        return []

    all_word_ranges = []
    for row in rows:
        for w in row:
            all_word_ranges.append((w['left'], w['left'] + w['width']))

    if not all_word_ranges:
        return []

    min_x = min(r[0] for r in all_word_ranges)
    max_x = max(r[1] for r in all_word_ranges)

    resolution = 4
    width_px = (max_x - min_x) // resolution + 1
    coverage = [0] * width_px
    for start, end in all_word_ranges:
        for px in range((start - min_x) // resolution, (end - min_x) // resolution + 1):
            if 0 <= px < width_px:
                coverage[px] += 1

    in_gap = coverage[0] == 0
    col_starts = [min_x] if not in_gap else []
    col_ends = []
    gap_threshold = max(1, len(rows) // 4)

    for i in range(1, len(coverage)):
        prev_gap = coverage[i - 1] <= gap_threshold
        curr_gap = coverage[i] <= gap_threshold
        x = min_x + i * resolution
        if prev_gap and not curr_gap:
            col_starts.append(x)
        elif not prev_gap and curr_gap:
            col_ends.append(x)

    if len(col_starts) > len(col_ends):
        col_ends.append(max_x)

    if not col_starts:
        col_starts = [min_x]
        col_ends = [max_x]

    num_cols = len(col_starts)

    def find_col(left, right):
        center = (left + right) / 2
        best_idx, best_dist = 0, float('inf')
        for i, (cs, ce) in enumerate(zip(col_starts, col_ends)):
            col_center = (cs + ce) / 2
            dist = abs(center - col_center)
            if dist < best_dist:
                best_dist = dist
                best_idx = i
        return best_idx

    table_rows = []
    for row in rows:
        cells = [''] * num_cols
        for w in row:
            ci = find_col(w['left'], w['left'] + w['width'])
            cells[ci] = (cells[ci] + ' ' + w['text']).strip()
        table_rows.append(cells)

    return table_rows


def extract_tables_claude(image_path, api_key):
    """Use Claude Vision API to extract table from image."""
    ext = image_path.rsplit('.', 1)[1].lower()
    media_type_map = {'jpg': 'image/jpeg', 'jpeg': 'image/jpeg', 'png': 'image/png', 'pdf': 'application/pdf'}
    media_type = media_type_map.get(ext, 'image/jpeg')

    with open(image_path, 'rb') as f:
        image_data = base64.standard_b64encode(f.read()).decode('utf-8')

    prompt = (
        "This image contains a table. Extract ALL data from it into a JSON array of arrays. "
        "Each inner array is one row, each element is one cell. "
        "Preserve all text exactly as written, including Cyrillic characters. "
        "For merged/multi-line header cells, repeat the header text across the merged columns. "
        "For multi-level merged headers, combine parent and child header text into one cell. "
        "Return ONLY valid JSON — no explanation, no markdown, no code fences."
    )

    payload = {
        "model": "claude-haiku-4-5-20251001",
        "max_tokens": 4096,
        "messages": [{
            "role": "user",
            "content": [
                {
                    "type": "image",
                    "source": {
                        "type": "base64",
                        "media_type": media_type,
                        "data": image_data,
                    }
                },
                {"type": "text", "text": prompt}
            ]
        }]
    }

    headers = {
        "x-api-key": api_key,
        "anthropic-version": "2023-06-01",
        "content-type": "application/json",
    }

    response = httpx.post(
        "https://api.anthropic.com/v1/messages",
        headers=headers,
        json=payload,
        timeout=60
    )

    if response.status_code != 200:
        err = response.json().get('error', {}).get('message', 'Unknown API error')
        raise ValueError(f"Claude API error: {err}")

    result = response.json()
    text = result['content'][0]['text'].strip()

    # Strip markdown code fences if present
    if text.startswith('```'):
        text = text.split('\n', 1)[1] if '\n' in text else text
        text = text.rsplit('```', 1)[0].strip()

    table = json.loads(text)
    return [table]  # wrap in list to match multi-table format


def tables_to_excel(tables, output_path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill('solid', start_color='1E3A5F')
    alt_fill    = PatternFill('solid', start_color='EBF2FA')
    header_font = Font(bold=True, color='FFFFFF', name='Calibri', size=11)
    body_font   = Font(name='Calibri', size=10)
    center      = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_align  = Alignment(horizontal='left',   vertical='center', wrap_text=True)

    thin   = Side(style='thin', color='BDC7D8')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for idx, table in enumerate(tables, 1):
        ws = wb.create_sheet(title=f'Table {idx}')
        ws.sheet_view.showGridLines = False

        for ri, row in enumerate(table, 1):
            for ci, cell_val in enumerate(row, 1):
                cell = ws.cell(row=ri, column=ci, value=str(cell_val) if cell_val is not None else '')
                cell.border = border
                if ri == 1:
                    cell.fill      = header_fill
                    cell.font      = header_font
                    cell.alignment = center
                else:
                    cell.font      = body_font
                    cell.alignment = left_align
                    if ri % 2 == 0:
                        cell.fill = alt_fill

        for col in ws.columns:
            max_len    = 0
            col_letter = col[0].column_letter
            for c in col:
                if c.value:
                    max_len = max(max_len, len(str(c.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 10), 50)

        ws.row_dimensions[1].height = 22

    if not wb.sheetnames:
        ws = wb.create_sheet('No Data')
        ws['A1'] = 'No tables detected.'

    wb.save(output_path)


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/extract', methods=['POST'])
def extract():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file     = request.files['file']
    lang_key = request.form.get('language', 'both')
    method   = request.form.get('method', 'auto')
    api_key  = request.form.get('api_key', '').strip()

    if not file or not allowed_file(file.filename):
        return jsonify({'error': 'Invalid file. Upload PDF, PNG, or JPG.'}), 400

    if method == 'claude' and not api_key:
        return jsonify({'error': 'Claude Vision requires an Anthropic API key. Please enter your key above.'}), 400

    if method == 'claude' and not api_key.startswith('sk-ant-'):
        return jsonify({'error': 'Invalid API key format. It should start with sk-ant-'}), 400

    uid         = str(uuid.uuid4())[:8]
    filename    = secure_filename(file.filename)
    ext         = filename.rsplit('.', 1)[1].lower()
    upload_path = os.path.join(UPLOAD_FOLDER, f'{uid}_{filename}')
    file.save(upload_path)

    pdf_path  = upload_path
    converted = False

    try:
        lang_conf      = LANG_CONFIGS.get(lang_key, LANG_CONFIGS['both'])
        tesseract_lang = lang_conf['tesseract']
        tables         = []
        used_method    = method

        # ── Claude Vision ──────────────────────────────────────
        if method == 'claude':
            tables      = extract_tables_claude(upload_path, api_key)
            used_method = 'claude'

        else:
            # Convert image → PDF for pdfplumber/OCR
            if ext in ('png', 'jpg', 'jpeg'):
                pdf_path  = png_to_pdf(upload_path)
                converted = True

            # Auto or native: try pdfplumber first
            if method in ('auto', 'native'):
                tables      = extract_tables_pdfplumber(pdf_path)
                used_method = 'native'

            # Fall back to OCR if no tables found, or OCR explicitly selected
            if not tables or method == 'ocr':
                tables      = extract_tables_ocr(pdf_path, lang=tesseract_lang)
                used_method = 'ocr'

        if not tables:
            return jsonify({'error': 'No tables found in the document.'}), 422

        output_name = f'extracted_{uid}.xlsx'
        output_path = os.path.join(OUTPUT_FOLDER, output_name)
        tables_to_excel(tables, output_path)

        return jsonify({
            'success': True,
            'file':    output_name,
            'tables':  len(tables),
            'method':  used_method,
            'language': lang_conf['label'],
        })

    except ValueError as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        return jsonify({'error': str(e)}), 500

    finally:
        for p in [upload_path, pdf_path if converted else None]:
            if p and os.path.exists(p):
                try:
                    os.remove(p)
                except Exception:
                    pass


@app.route('/download/<filename>')
def download(filename):
    filename = os.path.basename(filename)
    path     = os.path.join(OUTPUT_FOLDER, filename)
    if not os.path.exists(path):
        return jsonify({'error': 'File not found'}), 404
    return send_file(path, as_attachment=True, download_name='extracted_table.xlsx')


if __name__ == '__main__':
    app.run(debug=True, port=5050)