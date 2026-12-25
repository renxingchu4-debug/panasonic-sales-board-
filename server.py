"""哥伦比亚松下销售零售数据看板 — 后端服务。

启动：python server.py
默认监听 0.0.0.0:8000，部署到云主机后把端口开放即可分享。
"""
import hashlib
import hmac
import json
import os
import secrets
import sqlite3
import tempfile
import time
from functools import wraps

from flask import Flask, jsonify, request, send_from_directory, make_response

import engine

BASE = os.path.dirname(os.path.abspath(__file__))
# 数据库路径可由 DB_PATH 指定（云平台挂载持久化卷时指向卷内路径）
DB = os.environ.get('DB_PATH', os.path.join(BASE, 'board.db'))
SAMPLE_JSON = os.path.join(BASE, 'sample_data.json')
if not os.path.exists(SAMPLE_JSON):
    SAMPLE_JSON = os.path.join(os.path.dirname(BASE), 'dashboard_data.json')

# ---------------- 配置（可通过环境变量覆盖） ----------------
UPLOAD_PWD = os.environ.get('UPLOAD_PWD', 'Panasonic2026')
VIEW_PWD = os.environ.get('VIEW_PWD', 'Ver2026')
TOKEN_TTL = 60 * 60 * 24 * 30  # 访问口令登录有效期 30 天

app = Flask(__name__)


def db():
    parent = os.path.dirname(DB)
    if parent:
        os.makedirs(parent, exist_ok=True)
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = db()
    conn.execute('CREATE TABLE IF NOT EXISTS months (k TEXT PRIMARY KEY, v TEXT)')
    conn.execute('CREATE TABLE IF NOT EXISTS inv (id INTEGER PRIMARY KEY CHECK(id=1), v TEXT)')
    conn.execute('CREATE TABLE IF NOT EXISTS config (k TEXT PRIMARY KEY, v TEXT)')
    conn.commit()
    if not conn.execute("SELECT v FROM config WHERE k='secret'").fetchone():
        conn.execute('INSERT INTO config VALUES (?, ?)', ('secret', secrets.token_hex(32)))
    # 首次启动导入示例数据
    if not conn.execute('SELECT 1 FROM months LIMIT 1').fetchone():
        seed_sample(conn)
    conn.commit()
    conn.close()


def seed_sample(conn=None):
    own = conn is None
    conn = conn or db()
    conn.execute('DELETE FROM months')
    conn.execute('DELETE FROM inv')
    if os.path.exists(SAMPLE_JSON):
        d = json.load(open(SAMPLE_JSON, encoding='utf-8'))
        mk = d['meta']['date_start'][:7]
        mo = {k: d[k] for k in ('meta', 'daily', 'models', 'chains', 'stores', 'size', 'tech', 'city', 'online')}
        conn.execute('INSERT INTO months VALUES (?, ?)', (mk, json.dumps(mo, ensure_ascii=False)))
        conn.execute('INSERT INTO inv VALUES (1, ?)', (json.dumps(d['inv'], ensure_ascii=False),))
    if own:
        conn.commit()
        conn.close()


def get_store():
    conn = db()
    months = {r['k']: json.loads(r['v']) for r in conn.execute('SELECT k, v FROM months')}
    row = conn.execute('SELECT v FROM inv WHERE id=1').fetchone()
    inv = json.loads(row['v']) if row else {'total': 0, 'avail': 0, 'res': 0, 'rows': 0, 'models': [], 'chains': []}
    conn.close()
    return {'months': months, 'inv': inv}


def save_store(months, inv):
    conn = db()
    conn.execute('DELETE FROM months')
    for k, v in months.items():
        conn.execute('INSERT INTO months VALUES (?, ?)', (k, json.dumps(v, ensure_ascii=False)))
    conn.execute('DELETE FROM inv')
    if inv is not None:
        conn.execute('INSERT INTO inv VALUES (1, ?)', (json.dumps(inv, ensure_ascii=False),))
    conn.commit()
    conn.close()


def secret():
    conn = db()
    s = conn.execute("SELECT v FROM config WHERE k='secret'").fetchone()['v']
    conn.close()
    return s.encode()


def make_token():
    payload = str(int(time.time()) + TOKEN_TTL)
    sig = hmac.new(secret(), payload.encode(), hashlib.sha256).hexdigest()
    return payload + '.' + sig


def verify_token(tok):
    if not tok or '.' not in tok:
        return False
    payload, sig = tok.rsplit('.', 1)
    try:
        if int(payload) < time.time():
            return False
    except ValueError:
        return False
    expect = hmac.new(secret(), payload.encode(), hashlib.sha256).hexdigest()
    return hmac.compare_digest(sig, expect)


def require_view(fn):
    @wraps(fn)
    def wrapper(*a, **kw):
        tok = request.cookies.get('tok') or request.headers.get('X-Token', '')
        if not verify_token(tok):
            return jsonify({'error': 'unauthorized'}), 401
        return fn(*a, **kw)
    return wrapper


@app.route('/')
def index():
    return send_from_directory(os.path.join(BASE, 'static'), 'index.html')


@app.route('/api/login', methods=['POST'])
def login():
    pwd = (request.get_json(silent=True) or {}).get('password', '')
    if not hmac.compare_digest(str(pwd), VIEW_PWD):
        return jsonify({'error': 'bad password'}), 401
    resp = make_response(jsonify({'ok': True}))
    resp.set_cookie('tok', make_token(), httponly=True, samesite='Lax', max_age=TOKEN_TTL)
    return resp


@app.route('/api/logout', methods=['POST'])
def logout():
    resp = make_response(jsonify({'ok': True}))
    resp.delete_cookie('tok')
    return resp


@app.route('/api/data')
@require_view
def data():
    return jsonify(get_store())


@app.route('/api/upload', methods=['POST'])
@require_view
def upload():
    pwd = request.form.get('password', '')
    if not hmac.compare_digest(str(pwd), UPLOAD_PWD):
        return jsonify({'error': 'bad upload password'}), 401
    f = request.files.get('file')
    if not f or not f.filename.lower().endswith(('.xlsx', '.xls')):
        return jsonify({'error': 'invalid file'}), 400
    fd_tmp, tmp = tempfile.mkstemp(suffix='.xlsx')
    os.close(fd_tmp)
    f.save(tmp)
    try:
        months_new, inv_new = engine.parse_workbook(tmp)
    except Exception as e:
        return jsonify({'error': 'parse failed: ' + str(e)}), 400
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    store = get_store()
    store['months'].update(months_new)
    if inv_new is not None:
        store['inv'] = inv_new
    save_store(store['months'], store['inv'])
    return jsonify({'ok': True, 'imported': sorted(months_new.keys()), 'months': sorted(store['months'].keys())})


@app.route('/api/reset', methods=['POST'])
@require_view
def reset():
    pwd = request.form.get('password', '')
    if not hmac.compare_digest(str(pwd), UPLOAD_PWD):
        return jsonify({'error': 'bad password'}), 401
    seed_sample()
    return jsonify({'ok': True})


@app.route('/api/share')
@require_view
def share():
    return jsonify({'url': request.host_url.rstrip('/') + '/', 'hint': 'access password required'})


# 模块加载即初始化数据库（gunicorn 启动不会执行 __main__，必须放这里）
init_db()

if __name__ == '__main__':
    port = int(os.environ.get('PORT', '8000'))
    app.run(host='0.0.0.0', port=port, debug=False)
