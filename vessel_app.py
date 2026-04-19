"""
Vessel Tracker - Flask Web 应用
依赖：pip install flask curl-cffi beautifulsoup4
运行：python vessel_app.py  然后访问 http://localhost:5000
"""

import json
import re
import time
import os
import io
import datetime
from flask import Flask, request, Response, jsonify, send_file
from curl_cffi import requests as cffi_requests
from bs4 import BeautifulSoup
import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app = Flask(__name__, template_folder=os.path.join(BASE_DIR, 'templates'))
EDITS_FILE = os.path.join(BASE_DIR, 'saved_edits.json')

BASE_URL = "https://www.vesselfinder.com"
HEADERS = {
    "accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "accept-language": "en-US,en;q=0.9",
    "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
}

# 代理配置 - 从环境变量读取，本地不设置则不使用代理
# Railway 上在 Variables 里设置：PROXY_URL=http://user:pass@host:port
# 推荐免费代理：https://www.webshare.io（注册免费获得10个住宅代理）
PROXY_URL = os.environ.get('PROXY_URL', '')

def create_session():
    s = cffi_requests.Session()
    s.impersonate = "chrome131"
    s.headers.update(HEADERS)
    if PROXY_URL:
        s.proxies = {"http": PROXY_URL, "https": PROXY_URL}
        print(f"  [代理] 使用代理: {PROXY_URL[:30]}...")
    return s

def search_vessel(session, ship_name: str) -> list:
    search_url = f"{BASE_URL}/vessels?name={ship_name.replace(' ', '+')}"
    try:
        resp = session.get(search_url, timeout=20)
        resp.raise_for_status()
    except Exception:
        return []
    results = []
    try:
        soup = BeautifulSoup(resp.text, "html.parser")
        table = soup.find("table", class_="results")
        if not table:
            return []
        for row in table.find_all("tr")[1:]:
            try:
                cols = row.find_all("td")
                if len(cols) < 2:
                    continue
                # 船名和船型分开
                lines = [t.strip() for t in cols[0].get_text('\n').split('\n') if t.strip()]
                name        = lines[0] if lines else ""
                vessel_type = lines[1] if len(lines) > 1 else ""
                built = cols[1].get_text(strip=True) if len(cols) > 1 else ""
                gt    = cols[2].get_text(strip=True) if len(cols) > 2 else ""
                dwt   = cols[3].get_text(strip=True) if len(cols) > 3 else ""
                link = row.find("a", href=re.compile(r"/vessels/details/"))
                if not link:
                    continue
                href = link.get("href", "")
                imo_m = re.search(r'/details/(\d+)', href)
                imo = imo_m.group(1) if imo_m else ""
                if not href.startswith("http"):
                    href = BASE_URL + href
                results.append({"name": name, "type": vessel_type,
                                "imo": imo, "built": built,
                                "gt": gt, "dwt": dwt, "url": href})
            except Exception:
                continue
    except Exception:
        pass
    return results

def get_vessel_details(session, vessel: dict) -> dict:
    url = vessel.get("url", "")
    if not url:
        return {}
    try:
        session.get("https://www.vesselfinder.com/", timeout=10)
        time.sleep(0.5)
        resp = session.get(url, timeout=20)
        resp.raise_for_status()
    except Exception:
        return {}
    info = {}
    try:
        text = BeautifulSoup(resp.text, "html.parser").get_text()
        dm = re.search(r'Destination\s*\n([^\n]+)\s*\nETA:\s*([A-Za-z]{3}\s+\d+,\s*\d{2}:\d{2})', text)
        if dm:
            info['\u76ee\u7684\u6e2f'] = dm.group(1).strip()
            info['ETA']              = dm.group(2).strip()
        else:
            d2 = re.search(r'Destination\s+([A-Za-z\s]+?)(?:\n|ETA)', text, re.IGNORECASE)
            if d2: info['\u76ee\u7684\u6e2f'] = d2.group(1).strip()
            e2 = re.search(r'ETA:\s*([A-Za-z]{3}\s+\d+,\s*\d{2}:\d{2})', text)
            if e2: info['ETA'] = e2.group(1).strip()
        sm = re.search(r'Course / Speed\s+[\d.]+\u00b0\s*/\s*([\d.]+)\s*kn', text)
        if sm: info['\u822a\u901f(kn)'] = sm.group(1)
        lp = re.search(r'Last Port\n([^\n]+)', text)
        if lp: info['\u4e0a\u4e00\u6e2f\u53e3'] = lp.group(1).strip()
        atd = None
        atd_patterns = [
            r'Last Port[\s\S]{0,220}?ATD[:\s]+([A-Za-z]{3}\s+\d{1,2},?\s*\d{2}:\d{2})',
            r'Last Port[\s\S]{0,220}?Departure[:\s]+([A-Za-z]{3}\s+\d{1,2},?\s*\d{2}:\d{2})',
            r'ATD[:\s]+([A-Za-z]{3}\s+\d{1,2},?\s*\d{2}:\d{2})'
        ]
        for ptn in atd_patterns:
            m = re.search(ptn, text, re.IGNORECASE)
            if m:
                atd = m.group(1).strip()
                break
        if atd:
            info['\u4e0a\u6e2f\u79bb\u6e2f\u65f6\u95f4(AIS)'] = atd
        ns = re.search(r'Navigation Status\s+([^\n]+)', text)
        if ns: info['\u5bfc\u822a\u72b6\u6001'] = ns.group(1).strip()
        dr = re.search(r'Current draught\s+([0-9.]+)\s*m', text)
        if dr: info['\u5f53\u524d\u5403\u6c34(m)'] = dr.group(1)
        im = re.search(r'IMO[:\s]+(\d+)', text)
        if im: info['IMO'] = im.group(1)
        mm = re.search(r'MMSI[:\s]+(\d+)', text)
        if mm: info['MMSI'] = mm.group(1)
        fl = re.search(r'Flag[:\s]+([A-Z][A-Za-z\s]+?)(?:\n|$)', text)
        if fl: info['\u8239\u65d7\u56fd'] = fl.group(1).strip()
        gt = re.search(r'Gross Tonnage[:\s]+([0-9]+)', text)
        if gt: info['\u603b\u5428(GT)'] = gt.group(1)
        dw = re.search(r'Deadweight[:\s]+([0-9]+)', text)
        if dw: info['\u8f7d\u91cd\u5428(DWT)'] = dw.group(1)
        yb = re.search(r'Year of build[:\s]+(\d{4})', text)
        if yb: info['\u5efa\u9020\u5e74\u4efd'] = yb.group(1)
    except Exception:
        pass
    info['\u8239\u540d'] = vessel.get('name', '')
    info['\u8239\u578b'] = vessel.get('type', '')
    return info

def track_by_name(ship_name: str) -> dict:
    session = create_session()
    try:
        candidates = search_vessel(session, ship_name)
        if not candidates:
            return {'\u8239\u540d': ship_name, '\u9519\u8bef': '\u672a\u627e\u5230\u8be5\u8239'}
        target = candidates[0]
        info = get_vessel_details(session, target)
        info.setdefault('IMO',  target.get('imo', ''))
        info.setdefault('\u8239\u540d', target.get('name', ''))
        info.setdefault('\u8239\u578b', target.get('type', ''))
        return info
    finally:
        session.close()

def load_saved_edits() -> dict:
    if not os.path.exists(EDITS_FILE):
        return {}
    try:
        with open(EDITS_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}

def save_saved_edits(edits: dict) -> None:
    os.makedirs(BASE_DIR, exist_ok=True)
    with open(EDITS_FILE, 'w', encoding='utf-8') as f:
        json.dump(edits, f, ensure_ascii=False, indent=2)

def parse_excel_bytes(file_bytes: bytes) -> dict:
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    ws = wb.active

    # 查找表头行（包含 Vessel Name）
    header_row = None
    headers = {}
    for row_idx, row in enumerate(ws.iter_rows(), 1):
        for cell in row:
            if str(cell.value or '').strip() == 'Vessel Name':
                header_row = row_idx
                break
        if header_row:
            for cell in ws[header_row]:
                if cell.value:
                    headers[cell.column] = str(cell.value).strip()
            break

    if not header_row:
        raise ValueError('未找到表头行（需包含 Vessel Name 列）')

    # 目标列
    target_cols = ['BL number', 'Batch num', 'Destination', 'Vessel Name',
                   'ETA', 'Port of Depature', 'Port of discharging',
                   'STATUS vessel', 'Cargo']
    key_cols = {col: name for col, name in headers.items() if name in target_cols}

    rows = []
    # 从表头下一行开始读取，避免漏掉第一条数据
    for row in ws.iter_rows(min_row=header_row + 1):
        row_data = {}
        for c in row:
            if c.column in key_cols:
                val = c.value
                if isinstance(val, datetime.datetime):
                    val = val.strftime('%Y-%m-%d')
                elif val is not None:
                    val = str(val).strip()
                row_data[key_cols[c.column]] = val or ''
        vessel_name = row_data.get('Vessel Name', '').strip()
        if vessel_name:
            rows.append(row_data)

    # 去重船名，保留原始行数据
    seen = set()
    unique_vessels = []
    for r in rows:
        name = r.get('Vessel Name', '').strip().upper()
        if name and name not in seen:
            seen.add(name)
            unique_vessels.append(r.get('Vessel Name', '').strip())

    return {'vessels': unique_vessels, 'rows': rows}

@app.route('/')
def index():
    html_path = os.path.join(BASE_DIR, 'templates', 'index.html')
    with open(html_path, encoding='utf-8') as f:
        return f.read()

@app.route('/upload', methods=['POST'])
def upload():
    """Parse uploaded Excel and return vessels + row data."""
    file = request.files.get('file')
    if not file:
        return jsonify({'error': 'No file uploaded'}), 400

    try:
        return parse_excel_bytes(file.read())
    except Exception as e:
        return {'error': str(e)}, 500

@app.route('/query', methods=['POST'])
def query():
    data = request.get_json()
    ship_names = [s.strip() for s in data.get('ships', []) if s.strip()]

    def generate():
        for i, name in enumerate(ship_names):
            yield f"data: {json.dumps({'type':'progress','current':i+1,'total':len(ship_names),'name':name}, ensure_ascii=False)}\n\n"
            try:
                info = track_by_name(name)
            except Exception as e:
                info = {'\u8239\u540d': name, '\u9519\u8bef': str(e)}
            yield f"data: {json.dumps({'type':'vessel','data':info}, ensure_ascii=False)}\n\n"
            time.sleep(0.3)
        yield f"data: {json.dumps({'type':'done','total':len(ship_names)}, ensure_ascii=False)}\n\n"

    return Response(generate(), mimetype='text/event-stream',
                    headers={'Cache-Control': 'no-cache', 'X-Accel-Buffering': 'no'})

@app.route('/edits', methods=['GET'])
def edits():
    return jsonify({'edits': load_saved_edits()})

@app.route('/save_edits', methods=['POST'])
def save_edits():
    data = request.get_json(silent=True) or {}
    edits = data.get('edits', {})
    if not isinstance(edits, dict):
        return jsonify({'error': 'edits must be an object'}), 400
    save_saved_edits(edits)
    return jsonify({'ok': True, 'count': len(edits)})

@app.route('/export_excel', methods=['POST'])
def export_excel():
    data = request.get_json(silent=True) or {}
    rows = data.get('rows', [])
    headers = data.get('headers', [])
    if not isinstance(rows, list):
        return jsonify({'error': 'rows must be an array'}), 400
    if not isinstance(headers, list) or not headers:
        headers = [
            'Batch num',
            'Vessel Name', 'Vessel Type',
            'AIS Status', 'AIS Destination', 'AIS ETA', 'Last Port', '上港离港时间(AIS)',
            'BL number', 'ETA', 'Port of Depature', 'Port of discharging',
            'Cargo', 'Error'
        ]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Vessel Export'
    ws.append(headers)

    for row in rows:
        if not isinstance(row, dict):
            continue
        ws.append([row.get(h, '') for h in headers])

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    filename = f"vessel_export_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(
        out,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

if __name__ == '__main__':
    import webbrowser, threading
    port = int(os.environ.get('PORT', 5001))
    is_local = port == 5001
    if is_local:
        threading.Timer(1.5, lambda: webbrowser.open(f'http://localhost:{port}')).start()
    print(f'\n  Vessel Tracker \u542f\u52a8\u4e2d...')
    print(f'  \u8bbf\u95ee http://localhost:{port}')
    app.run(host='0.0.0.0', port=port, debug=False, threaded=True)
