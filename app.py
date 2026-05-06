import os
import re
import json
import xlrd
from flask import Flask, request, jsonify, send_from_directory
from datetime import datetime

app = Flask(__name__, static_folder='static')

UPLOAD_PASSWORD = os.environ.get('UPLOAD_PASSWORD', 'admin1234')
XLS_PATH = 'schedule.xls'
CACHE_PATH = 'events_cache.json'

_cache = None  # in-memory cache


# ── startup: load cache from disk ──────────────────────────
def load_cache():
    global _cache
    if os.path.exists(CACHE_PATH):
        try:
            with open(CACHE_PATH, 'r', encoding='utf-8') as f:
                _cache = json.load(f)
        except Exception:
            _cache = None

def save_cache(events):
    global _cache
    _cache = events
    with open(CACHE_PATH, 'w', encoding='utf-8') as f:
        json.dump(events, f, ensure_ascii=False)

load_cache()


# ── routes ─────────────────────────────────────────────────
@app.route('/')
def index():
    return send_from_directory('static', 'index.html')

@app.route('/upload')
def upload_page():
    return send_from_directory('static', 'upload.html')

@app.route('/api/data')
def api_data():
    if _cache is None:
        load_cache()
    return jsonify(_cache or [])

@app.route('/api/upload', methods=['POST'])
def api_upload():
    if request.form.get('password', '') != UPLOAD_PASSWORD:
        return jsonify({'error': '비밀번호가 틀렸습니다.'}), 403

    file = request.files.get('file')
    if not file:
        return jsonify({'error': '파일이 없습니다.'}), 400

    name = file.filename.lower()
    if not (name.endswith('.xls') or name.endswith('.xlsx')):
        return jsonify({'error': '.xls / .xlsx 파일만 지원합니다.'}), 400

    file.save(XLS_PATH)

    try:
        events = parse_excel(XLS_PATH)
        save_cache(events)
        return jsonify({'ok': True, 'count': len(events)})
    except Exception as e:
        return jsonify({'error': f'파싱 오류: {e}'}), 500


# ── Excel parsing ───────────────────────────────────────────
def norm(v):
    return str(v).replace(' ', '').replace('\n', '').replace('\r', '')

def clean(v, ctype=None):
    if v is None:
        return ''
    if ctype == 2:  # numeric
        n = float(v)
        return str(int(n)) if n == int(n) else str(n)
    s = str(v).strip()
    return '' if (not s or s in ('-', '–', '—')) else s

def parse_excel(path):
    wb = xlrd.open_workbook(path)

    # '20XX출강' 패턴 시트 우선 선택 (e.g. 2026출강), 없으면 '출강' 포함 마지막 시트
    names = wb.sheet_names()
    year_sheets = [n for n in names if re.search(r'\d{4}출강', n)]
    if year_sheets:
        sheet_name = year_sheets[-1]  # 가장 최신 연도
    else:
        sheet_name = next((n for n in reversed(names) if '출강' in n), None)
    ws = wb.sheet_by_name(sheet_name) if sheet_name else wb.sheet_by_index(0)

    # 헤더 행 탐지
    hrow_idx = 0
    for r in range(min(10, ws.nrows)):
        for c in range(ws.ncols):
            h = norm(ws.cell(r, c).value)
            if '교육일자' in h or '교육일시' in h:
                hrow_idx = r
                break

    # 컬럼 매핑
    col = {}
    for c in range(ws.ncols):
        h = norm(ws.cell(hrow_idx, c).value)
        if 'date'        not in col and ('교육일자' in h or '교육일시' in h): col['date']        = c
        if 'time'        not in col and '교육시간'   in h:                    col['time']        = c
        if 'region'      not in col and '지역'        in h:                    col['region']      = c
        if 'eduType'     not in col and '교육형태'   in h:                    col['eduType']     = c
        if 'course'      not in col and '교육과정'   in h:                    col['course']      = c
        if 'institution' not in col and '기관명'      in h:                    col['institution'] = c
        if 'count'       not in col and '교육인원'   in h:                    col['count']       = c
        if 'total'       not in col and '합계'        in h:                    col['total']       = c
        if 'instructor'  not in col and '주강사'      in h and '비' not in h:  col['instructor']  = c
        if 'assistInst'  not in col and '보조강사'   in h and '비' not in h:  col['assistInst']  = c

    defaults = {'date':4,'time':5,'region':6,'eduType':7,'course':8,
                'institution':9,'count':10,'total':11,'instructor':14,'assistInst':16}
    for k, v in defaults.items():
        col.setdefault(k, v)

    events = []
    for r in range(hrow_idx + 1, ws.nrows):
        dc = ws.cell(r, col['date'])
        if dc.ctype != 3:
            continue
        try:
            dt = xlrd.xldate_as_datetime(dc.value, wb.datemode)
            date_str = dt.strftime('%Y-%m-%d')
        except Exception:
            continue

        def g(key):
            c = col.get(key)
            if c is None or c >= ws.ncols:
                return ''
            cell = ws.cell(r, c)
            return clean(cell.value, cell.ctype)

        events.append({
            'key':         date_str,
            'time':        g('time'),
            'region':      g('region'),
            'eduType':     g('eduType'),
            'course':      g('course') or '(미분류)',
            'institution': g('institution'),
            'count':       g('count'),
            'total':       g('total'),
            'instructor':  g('instructor'),
            'assistInst':  g('assistInst'),
        })

    return events


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
