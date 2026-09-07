import os
import uuid
import shutil
import tempfile
from datetime import date, datetime
from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
from io import BytesIO

app = Flask(__name__)
UPLOAD_FOLDER = os.path.join(tempfile.gettempdir(), 'excel_combiner_uploads')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

merged_files = {}

def normalize_headers(df):
    new_cols, seen = [], {}
    for c in df.columns:
        if pd.isna(c) or str(c).strip() == '':
            key = 'Unnamed'
        else:
            key = str(c).strip().lower()
        if key in seen:
            seen[key] += 1
            key = f"{key}_{seen[key]}"
        else:
            seen[key] = 1
        new_cols.append(key)
    df.columns = new_cols
    return df

def cell_to_str(v):
    if v is None or pd.isna(v):
        return ''
    if isinstance(v, datetime):
        return v.date().isoformat()
    return str(v)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_files():
    files = request.files.getlist('files')
    if not files or all(f.filename == '' for f in files):
        return jsonify({'error': 'No files selected'}), 400

    # Client streams files one at a time into a shared session dir, so
    # accept an existing session_dir and append rather than always creating
    # a fresh one.
    session_dir = request.form.get('session_dir', '')
    if session_dir and os.path.isdir(session_dir):
        new_session = False
    else:
        session_dir = tempfile.mkdtemp(dir=UPLOAD_FOLDER)
        new_session = True

    saved = []
    for f in files:
        if f.filename == '':
            continue
        ext = os.path.splitext(f.filename)[1].lower()
        if ext not in ('.xlsx', '.xls'):
            if new_session:
                shutil.rmtree(session_dir, ignore_errors=True)
            return jsonify({
                'error': f'Unsupported file type: {ext}. Only .xlsx and .xls are allowed.',
                'filename': f.filename
            }), 400
        filepath = os.path.join(session_dir, f.filename)
        f.save(filepath)
        try:
            # ponytail: each workbook is read here for its shape and again at
            # /merge for the concat. Acceptable: files on disk stay the single
            # source of truth; upgrade by caching normalized DataFrames as
            # pickles in session_dir.
            df = pd.read_excel(filepath)
        except Exception as e:
            if new_session:
                shutil.rmtree(session_dir, ignore_errors=True)
            elif os.path.exists(filepath):
                os.remove(filepath)
            return jsonify({
                'error': f"Could not read '{f.filename}': {e}",
                'filename': f.filename
            }), 400
        saved.append({
            'name': f.filename,
            'size': os.path.getsize(filepath),
            'cols': int(df.shape[1]),
            'rows': int(df.shape[0])
        })

    return jsonify({'session_dir': session_dir, 'files': saved}), 200

@app.route('/merge', methods=['POST'])
def merge_files():
    data = request.get_json()
    session_dir = data.get('session_dir')
    include = data.get('files')
    if not session_dir or not os.path.isdir(session_dir):
        return jsonify({'error': 'No uploaded files found. Please upload files first.'}), 400

    try:
        excel_files = [f for f in os.listdir(session_dir) if f.lower().endswith(('.xlsx', '.xls'))]
        if include is not None:
            excel_files = [f for f in excel_files if f in include]
        if not excel_files:
            return jsonify({'error': 'No Excel files to merge.'}), 400

        df_list = []
        cols_by_file = {}
        for fname in sorted(excel_files):
            fpath = os.path.join(session_dir, fname)
            df = pd.read_excel(fpath)
            df = normalize_headers(df)
            df_list.append(df)
            cols_by_file[fname] = list(df.columns)

        merged_df = pd.concat(df_list, sort=False, ignore_index=True)

        col_counts = {}
        for cols in cols_by_file.values():
            for c in set(cols):
                col_counts[c] = col_counts.get(c, 0) + 1
        matched_columns = sorted(c for c, n in col_counts.items() if n > 1)
        new_columns_by_file = {
            fname: [c for c in cols if col_counts[c] == 1]
            for fname, cols in cols_by_file.items()
        }

        preview = {
            'columns': [str(c) for c in merged_df.columns],
            'rows': [
                [cell_to_str(v) for v in row]
                for row in merged_df.head(5).itertuples(index=False, name=None)
            ]
        }

        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            merged_df.to_excel(writer, index=False, sheet_name='Combined')
        output.seek(0)

        timestamp = datetime.now().strftime('%d-%m-%Y')
        filename = f'combined_excel_{timestamp}.xlsx'

        download_id = str(uuid.uuid4())
        merged_files[download_id] = {'data': output, 'filename': filename}

        shutil.rmtree(session_dir, ignore_errors=True)

        return jsonify({
            'download_id': download_id,
            'filename': filename,
            'total_rows': int(merged_df.shape[0]),
            'total_cols': int(merged_df.shape[1]),
            'total_bytes': len(output.getvalue()),
            'matched_columns': matched_columns,
            'new_columns_by_file': new_columns_by_file,
            'preview': preview
        }), 200
    except Exception as e:
        shutil.rmtree(session_dir, ignore_errors=True)
        return jsonify({'error': str(e)}), 500

@app.route('/download/<download_id>', methods=['GET'])
def download_file(download_id):
    entry = merged_files.pop(download_id, None)
    if entry is None:
        return jsonify({'error': 'Download link expired or invalid.'}), 404
    return send_file(
        entry['data'],
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=entry['filename']
    )

@app.route('/clear', methods=['POST'])
def clear_files():
    data = request.get_json()
    session_dir = data.get('session_dir')
    if session_dir and os.path.isdir(session_dir):
        shutil.rmtree(session_dir, ignore_errors=True)
    return jsonify({'message': 'Cleared'}), 200

if __name__ == '__main__':
    app.run(debug=True,port=9898)
