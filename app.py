"""
FileFlux Backend API
Author: SAIRAJ SUVARNA
Server-side file conversion using LibreOffice, WeasyPrint, Camelot, and Pandas
"""

import os, uuid, subprocess, tempfile, traceback
from pathlib import Path
from flask import Flask, request, jsonify, send_file, after_this_request
from flask_cors import CORS
from werkzeug.utils import secure_filename

app = Flask(__name__)
CORS(app)

UPLOAD_FOLDER = tempfile.gettempdir()
MAX_FILE_SIZE = 50 * 1024 * 1024
app.config['MAX_CONTENT_LENGTH'] = MAX_FILE_SIZE

def tmp_path(ext=''):
    return os.path.join(UPLOAD_FOLDER, f'ff_{uuid.uuid4().hex}{ext}')

def cleanup(*paths):
    for p in paths:
        try:
            if p and os.path.exists(p): os.remove(p)
        except: pass

def save_upload(file):
    ext = '.' + secure_filename(file.filename).rsplit('.', 1)[-1].lower()
    path = tmp_path(ext)
    file.save(path)
    return path

def libreoffice_convert(input_path, output_format, output_dir=None):
    if output_dir is None: output_dir = UPLOAD_FOLDER
    cmd = ['libreoffice','--headless','--norestore','--nofirststartwizard',
           '--convert-to', output_format, '--outdir', output_dir, input_path]
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    if result.returncode != 0:
        raise Exception(f'LibreOffice error: {result.stderr or result.stdout}')
    input_basename = Path(input_path).stem
    simple_ext = output_format.split(':')[0]
    output_path = os.path.join(output_dir, f'{input_basename}.{simple_ext}')
    if not os.path.exists(output_path):
        matches = list(Path(output_dir).glob(f'{input_basename}.*'))
        if matches: output_path = str(matches[0])
        else: raise Exception(f'Output not found: {output_path}')
    return output_path

@app.route('/', methods=['GET'])
def index():
    return jsonify({'status':'ok','service':'FileFlux Backend API','author':'SAIRAJ SUVARNA','version':'2.0'})

@app.route('/health', methods=['GET'])
def health():
    checks = {}
    try:
        r = subprocess.run(['libreoffice','--version'], capture_output=True, text=True, timeout=10)
        checks['libreoffice'] = 'ok' if r.returncode==0 else 'missing'
        checks['libreoffice_version'] = r.stdout.strip()
    except: checks['libreoffice'] = 'missing'
    try:
        import weasyprint; checks['weasyprint'] = 'ok'
    except: checks['weasyprint'] = 'missing'
    try:
        import pdfplumber; checks['pdfplumber'] = 'ok'
    except: checks['pdfplumber'] = 'missing'
    try:
        import pandas; checks['pandas'] = 'ok'
    except: checks['pandas'] = 'missing'
    return jsonify({'status':'ok','checks':checks})

@app.route('/convert/pdf-to-docx', methods=['POST'])
def pdf_to_docx():
    if 'file' not in request.files: return jsonify({'error':'No file'}),400
    file = request.files['file']
    input_path = save_upload(file); output_path = None
    try:
        output_path = libreoffice_convert(input_path, 'docx')
        name = Path(file.filename).stem + '.docx'
        @after_this_request
        def cleanup_files(r): cleanup(input_path, output_path); return r
        return send_file(output_path, mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document', as_attachment=True, download_name=name)
    except Exception as e:
        cleanup(input_path, output_path); return jsonify({'error':str(e)}),500

@app.route('/convert/docx-to-pdf', methods=['POST'])
def docx_to_pdf():
    if 'file' not in request.files: return jsonify({'error':'No file'}),400
    file = request.files['file']
    input_path = save_upload(file); output_path = None
    try:
        output_path = libreoffice_convert(input_path, 'pdf:writer_pdf_Export')
        name = Path(file.filename).stem + '.pdf'
        @after_this_request
        def cleanup_files(r): cleanup(input_path, output_path); return r
        return send_file(output_path, mimetype='application/pdf', as_attachment=True, download_name=name)
    except Exception as e:
        cleanup(input_path, output_path); return jsonify({'error':str(e)}),500

@app.route('/convert/html-to-pdf', methods=['POST'])
def html_to_pdf():
    try:
        from weasyprint import HTML
        from weasyprint.text.fonts import FontConfiguration
    except ImportError:
        return jsonify({'error':'WeasyPrint not installed'}),500
    input_path = None; output_path = tmp_path('.pdf')
    try:
        if 'file' in request.files:
            file = request.files['file']; input_path = save_upload(file)
            name = Path(file.filename).stem + '.pdf'
            HTML(filename=input_path).write_pdf(output_path, presentational_hints=True)
        elif 'html' in request.form:
            name = 'converted.pdf'
            HTML(string=request.form['html']).write_pdf(output_path, presentational_hints=True)
        else:
            return jsonify({'error':'No file or html provided'}),400
        @after_this_request
        def cleanup_files(r): cleanup(input_path, output_path); return r
        return send_file(output_path, mimetype='application/pdf', as_attachment=True, download_name=name)
    except Exception as e:
        cleanup(input_path, output_path); return jsonify({'error':str(e),'trace':traceback.format_exc()}),500

@app.route('/convert/pdf-to-excel', methods=['POST'])
def pdf_to_excel():
    if 'file' not in request.files: return jsonify({'error':'No file'}),400
    file = request.files['file']
    input_path = save_upload(file); output_path = tmp_path('.xlsx')
    try:
        import pandas as pd, pdfplumber
        all_tables = []
        with pdfplumber.open(input_path) as pdf:
            for i, page in enumerate(pdf.pages):
                for t in (page.extract_tables() or []):
                    if t:
                        df = pd.DataFrame(t[1:], columns=t[0])
                        all_tables.append((f'Page{i+1}_{len(all_tables)+1}', df))
        if not all_tables:
            rows = []
            with pdfplumber.open(input_path) as pdf:
                for page in pdf.pages:
                    for line in (page.extract_text() or '').split('\n'):
                        if line.strip(): rows.append([line.strip()])
            all_tables = [('Content', pd.DataFrame(rows, columns=['Text']))]
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for sheet_name, df in all_tables:
                df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        name = Path(file.filename).stem + '.xlsx'
        @after_this_request
        def cleanup_files(r): cleanup(input_path, output_path); return r
        return send_file(output_path, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', as_attachment=True, download_name=name)
    except Exception as e:
        cleanup(input_path, output_path); return jsonify({'error':str(e),'trace':traceback.format_exc()}),500

@app.route('/convert/any-to-pdf', methods=['POST'])
def any_to_pdf():
    if 'file' not in request.files: return jsonify({'error':'No file'}),400
    file = request.files['file']
    input_path = save_upload(file); output_path = None
    try:
        output_path = libreoffice_convert(input_path, 'pdf')
        name = Path(file.filename).stem + '.pdf'
        @after_this_request
        def cleanup_files(r): cleanup(input_path, output_path); return r
        return send_file(output_path, mimetype='application/pdf', as_attachment=True, download_name=name)
    except Exception as e:
        cleanup(input_path, output_path); return jsonify({'error':str(e)}),500

@app.route('/convert/pdf-to-txt', methods=['POST'])
def pdf_to_txt():
    if 'file' not in request.files: return jsonify({'error':'No file'}),400
    file = request.files['file']
    input_path = save_upload(file); output_path = tmp_path('.txt')
    try:
        import pdfplumber
        parts = []
        with pdfplumber.open(input_path) as pdf:
            for i, page in enumerate(pdf.pages):
                parts.append(f'--- Page {i+1} ---\n{page.extract_text(layout=True) or ""}')
        with open(output_path,'w',encoding='utf-8') as f:
            f.write('\n\n'.join(parts))
        name = Path(file.filename).stem + '.txt'
        @after_this_request
        def cleanup_files(r): cleanup(input_path, output_path); return r
        return send_file(output_path, mimetype='text/plain', as_attachment=True, download_name=name)
    except Exception as e:
        cleanup(input_path, output_path); return jsonify({'error':str(e)}),500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    print(f'🚀 FileFlux Backend on port {port}')
    app.run(host='0.0.0.0', port=port, debug=os.environ.get('DEBUG','false').lower()=='true')
