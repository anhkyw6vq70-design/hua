import os
import json
import uuid
import tempfile
import time

from flask import Flask, request, jsonify, send_file, render_template

from excel_processor import (
    parse_excel, process_excel,
    POSSIBLE_SUBJECTS, REQUIRED_COLUMNS,
    ALL_TIERS, TIER_COLORS,
)

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

_file_store = {}

def _cleanup_old_files():
    now = time.time()
    expired = [uid for uid, (path, ts) in _file_store.items() if now - ts > 3600]
    for uid in expired:
        path, _ = _file_store.pop(uid, (None, None))
        if path and os.path.exists(path):
            try: os.remove(path)
            except OSError: pass

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/upload', methods=['POST'])
def api_upload():
    if 'file' not in request.files:
        return jsonify({'error': 'Please upload file'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'Please select file'}), 400
    if not file.filename.endswith('.xlsx'):
        return jsonify({'error': 'Only .xlsx supported'}), 400
    temp_dir = tempfile.gettempdir()
    upload_id = str(uuid.uuid4())
    save_path = os.path.join(temp_dir, f'upload_{upload_id}.xlsx')
    file.save(save_path)
    _file_store[upload_id] = (save_path, time.time())
    _cleanup_old_files()
    try:
        _, _, header_map, col_names_present, data_rows, subject_cols_present, detected_tiers = parse_excel(save_path)
        required_found = [c for c in REQUIRED_COLUMNS if c in header_map]
        subjects_found = subject_cols_present
        other_cols = list(col_names_present - set(REQUIRED_COLUMNS) - set(POSSIBLE_SUBJECTS))
        return jsonify({
            'upload_id': upload_id,
            'required_columns': required_found,
            'subject_columns': subjects_found,
            'other_columns': other_cols,
            'all_columns': list(col_names_present),
            'detected_tiers': sorted(detected_tiers, key=lambda t: ALL_TIERS.index(t) if t in ALL_TIERS else 999),
            'row_count': len(data_rows),
            'all_tiers': ALL_TIERS,
            'tier_colors': TIER_COLORS,
        })
    except ValueError as e:
        if os.path.exists(save_path):
            os.remove(save_path)
        _file_store.pop(upload_id, None)
        return jsonify({'error': str(e)}), 400

@app.route('/api/process', methods=['POST'])
def api_process():
    if 'file' not in request.files:
        return jsonify({'error': 'Please upload file'}), 400
    file = request.files['file']
    config_json = request.form.get('config', '{}')
    if file.filename == '':
        return jsonify({'error': 'File missing'}), 400
    try:
        config = json.loads(config_json)
    except json.JSONDecodeError:
        return jsonify({'error': 'Config format error'}), 400
    enabled_tiers = config.get('enabled_tiers', [])
    score_lines = config.get('score_lines', {})
    subject_cols_present = config.get('subject_columns', [])
    if not enabled_tiers:
        return jsonify({'error': 'Please enable at least one tier'}), 400
    temp_dir = tempfile.gettempdir()
    save_path = os.path.join(temp_dir, f'process_{uuid.uuid4()}.xlsx')
    file.save(save_path)
    try:
        output_path = process_excel(
            filepath=save_path,
            enabled_tiers=enabled_tiers,
            score_lines=score_lines,
            subject_cols_present=subject_cols_present,
        )
        return send_file(
            output_path,
            as_attachment=True,
            download_name='score_analysis_output.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
    except Exception as e:
        return jsonify({'error': f'Processing failed: {str(e)}'}), 500
    finally:
        if os.path.exists(save_path):
            try: os.remove(save_path)
            except OSError: pass

if __name__ == '__main__':
    print('Starting server on http://127.0.0.1:5000')
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 5000)), debug=False)
