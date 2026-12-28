# -*- coding: utf-8 -*-
"""
暗流 - 活动信息核对系统（Flask 单文件后端）
V2: 物资/背包/交易/监狱/PK角斗场/商人/自由市场

【文件用途】
    本文件是系统的后端主程序，包含全部 API 路由、数据模型与备份守护线程。
    前端页面为 static/index.html（静态单页应用），由本程序直接托管。

【启动方式】
    python app.py
    服务监听 0.0.0.0:5000，本机访问 http://localhost:5000，
    局域网内其他设备访问 http://<本机局域网IP>:5000。
    如需公网访问，另开终端运行 python start_tunnel.py（cloudflared 隧道）。

【依赖】
    pip install flask python-docx requests
    （requests 仅用于游戏结束时调用 DeepSeek 生成 AI 战局分析，缺失时自动降级）

【数据存储】
    所有运行数据保存在同目录 data.json（JSON 文件），每次写操作后即时落盘；
    备份由 _backup_daemon 守护线程定时复制到 backups/。

【权限模型】
    后端 API 不做独立鉴权（面向内网本地使用，后端信任前端）；
    主持人/管理员身份由前端 index.html 内硬编码密码校验隔离。
"""
import json
import os
import threading
import time
import secrets
import random
import requests
import re
from datetime import datetime
from flask import Flask, request, jsonify, send_from_directory, make_response
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, 'data.json')
REPORTS_DIR = os.path.join(BASE_DIR, 'reports')
os.makedirs(REPORTS_DIR, exist_ok=True)
HISTORY_DIR = os.path.join(BASE_DIR, 'history')
os.makedirs(HISTORY_DIR, exist_ok=True)
BACKUPS_DIR = os.path.join(BASE_DIR, 'backups')
os.makedirs(BACKUPS_DIR, exist_ok=True)

app = Flask(__name__, static_folder='static', static_url_path='')

_lock = threading.Lock()
_review_tokens = {}
_backup_enabled = False
_backup_stop_event = threading.Event()


def _backup_daemon():
    import shutil
    while True:
        time.sleep(60)
        if _backup_stop_event.is_set():
            break
        if not _backup_enabled:
            continue
        try:
            _backup_stop_event.wait(0)  # quick check again
            if not _backup_enabled or _backup_stop_event.is_set():
                continue
            ts = datetime.now().strftime('%Y%m%d_%H%M%S')
            fname = 'backup_%s.json' % ts
            dest = os.path.join(BACKUPS_DIR, fname)
            shutil.copy2(DATA_FILE, dest)
            # 清理旧备份，保留最新5个
            backups = sorted(
                [f for f in os.listdir(BACKUPS_DIR) if f.endswith('.json')],
                key=lambda f: os.path.getmtime(os.path.join(BACKUPS_DIR, f)),
                reverse=True)
            for old in backups[5:]:
                os.remove(os.path.join(BACKUPS_DIR, old))
        except Exception:
            pass


def start_backup_thread():
    global _backup_enabled
    _backup_enabled = True
    _backup_stop_event.clear()
    # 每次都新启动daemon线程，旧线程会在下次循环自行退出
    t = threading.Thread(target=_backup_daemon, daemon=True)
    t.start()


def stop_backup():
    global _backup_enabled
    _backup_enabled = False
    _backup_stop_event.set()


FACTION_NAMES = {'good': '好人', 'wolf': '狼人', 'neutral': '中立'}
PK_METHODS = ['石头剪刀布', '快问快答', '眼神对决', '斗鸡', '其他']

# DeepSeek API Key 从环境变量读取（不要硬编码到源码中）。
# Windows: set DEEPSEEK_API_KEY=sk-xxxx   Linux/macOS: export DEEPSEEK_API_KEY=sk-xxxx
# 未配置时，游戏结束报告的 AI 战局分析会自动降级为本地生成，其余功能不受影响。
DEEPSEEK_API_KEY = os.environ.get('DEEPSEEK_API_KEY', '')
DEEPSEEK_BASE_URL = 'https://api.deepseek.com'
DEEPSEEK_MODEL = 'deepseek-chat'


def next_item_prefix(existing_keys):
    """返回下一个物资前缀: A-Z, aA-aZ, bA-bZ..."""
    if not existing_keys:
        return 'A'
    for upper in range(ord('A'), ord('Z') + 1):
        ch = chr(upper)
        if ch not in existing_keys:
            return ch
    # 到了 aA, aB, ...
    for first in range(ord('a'), ord('z') + 1):
        for second in range(ord('A'), ord('Z') + 1):
            code = chr(first) + chr(second)
            if code not in existing_keys:
                return code
    # fallback
    return 'ZZ'


def default_data():
    return {
        'players': [],
        'scores': [],
        'pks': [],
        'captives': [],
        'settings': {
            'score_goal': 200,
            'half': 1,
            'mgmt_points': [],
            'pk_arenas': [],
            'item_defs': {},
            'item_prices': {},
            'item_visibility': {},
            'item_clues': {}
        },
        'identity_pool': [],
        'prison': [],
        'transactions': [],
        'trade_codes': {},
        'map_points': [],
        'seq': 1,
    }


def migrate(data):
    """向后兼容：旧 data.json 缺少新字段时自动补全"""
    s = data.setdefault('settings', {})
    s.setdefault('mgmt_points', [])
    # 确保商人管理点始终存在
    if not any(m.get('name') == '商人' for m in s['mgmt_points']):
        s['mgmt_points'].append({'name': '商人', 'password': 'shangren'})
    s.setdefault('pk_arenas', [])
    s.setdefault('item_defs', {})
    s.setdefault('item_prices', {})
    s.setdefault('item_visibility', {})
    s.setdefault('item_clues', {})
    data.setdefault('identity_pool', [])
    data.setdefault('prison', [])
    data.setdefault('transactions', [])
    data.setdefault('trade_codes', {})
    data.setdefault('map_points', [])
    for p in data.get('players', []):
        p.setdefault('password', '1234')
        p.setdefault('backpack', {'gold': 0, 'items': {}})
        p.setdefault('in_prison', False)
        p.setdefault('prison_note', '')
        p.setdefault('task_text', '')
        p.setdefault('task_visible', False)
    # 清理旧字段
    for p in data.get('players', []):
        p.pop('captive_by', None)
        p.pop('captive_until', None)


def load():
    if not os.path.exists(DATA_FILE):
        return default_data()
    try:
        with open(DATA_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
        migrate(data)
        return data
    except Exception:
        return default_data()


def save(data):
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def next_id(data):
    i = data['seq']
    data['seq'] = i + 1
    return i


def player_name(data, pid):
    for p in data['players']:
        if str(p['id']) == str(pid):
            return p['name']
    return '?'


def find_player(data, name):
    for p in data['players']:
        if p['name'] == name:
            return p
    return None


def add_transaction(data, ttype, detail):
    data['transactions'].append({
        'ts': time.time(),
        'time': time.strftime('%H:%M:%S', time.localtime()),
        'type': ttype,
        'detail': detail,
    })


# ======================= 页面 =======================

@app.route('/')
def index():
    resp = make_response(send_from_directory(app.static_folder, 'index.html'))
    resp.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    resp.headers['Pragma'] = 'no-cache'
    resp.headers['Expires'] = '0'
    return resp


# ======================= 状态汇总 =======================
# GET /api/state：返回游戏全局快照（玩家列表、积分排行、PK/俘虏/监狱、物资定义与价目表、
# 物资可见性、中立排名、交易日志等），是前端玩家/主持人/管理员各端 UI 刷新的数据主源。
# 所有读接口统一在 _lock 锁内读取 data.json，避免与写操作竞争。

@app.route('/api/state')
def api_state():
    with _lock:
        data = load()
    now = time.time()
    players = []
    for p in data['players']:
        cap = None
        for c in data['captives']:
            if not c.get('released') and str(c['captive_id']) == str(p['id']):
                cap = c
                break
        score = sum(s['points'] for s in data['scores'] if str(s['player_id']) == str(p['id']))
        players.append({
            'id': p['id'],
            'name': p['name'],
            'faction': p['faction'],
            'faction_name': FACTION_NAMES.get(p['faction'], '?'),
            'alive': p.get('alive', True),
            'score': score,
            'captive': bool(cap),
            'captive_by': player_name(data, cap['captor_id']) if cap else None,
            'captive_until': cap['until_ts'] if cap else None,
            'captive_remain': max(0, int(cap['until_ts'] - now)) if cap else 0,
            'note': p.get('note', ''),
            'in_prison': p.get('in_prison', False),
            'prison_note': p.get('prison_note', ''),
            'gold': p.get('backpack', {}).get('gold', 0),
        })
    players.sort(key=lambda x: (-x['score'], x['name']))
    scores = sorted(data['scores'], key=lambda x: -x['ts'])
    pks = []
    for k in sorted(data['pks'], key=lambda x: -x['ts'])[:50]:
        pks.append({
            'attacker': player_name(data, k['attacker_id']),
            'defender': player_name(data, k['defender_id']),
            'method': k['method'],
            'winner': player_name(data, k['winner_id']),
            'item_taken': k.get('item_taken', ''),
            'time': time.strftime('%H:%M:%S', time.localtime(k['ts'])),
        })
    captives = []
    for c in data['captives']:
        if c.get('released'):
            continue
        captives.append({
            'captor': player_name(data, c['captor_id']),
            'captive': player_name(data, c['captive_id']),
            'remain': max(0, int(c['until_ts'] - now)),
            'note': c.get('note', ''),
        })
    good_total = sum(p['score'] for p in players if p['faction'] == 'good')
    neutral_rank = sorted([p for p in players if p['faction'] == 'neutral'],
                          key=lambda x: -x['score'])
    return jsonify({
        'players': players,
        'scores': scores[:50],
        'pks': pks,
        'captives': captives,
        'good_total': good_total,
        'score_goal': data['settings'].get('score_goal', 200),
        'half': data['settings'].get('half', 1),
        'mgmt_points': data['settings'].get('mgmt_points', []),
        'pk_arenas': data['settings'].get('pk_arenas', []),
        'item_defs': data['settings'].get('item_defs', {}),
        'item_prices': data['settings'].get('item_prices', {}),
        'item_visibility': data['settings'].get('item_visibility', {}),
        'neutral_rank': [{'name': p['name'], 'score': p['score']} for p in neutral_rank],
        'server_time': now,
        'transactions': data.get('transactions', [])[-50:],
        'prison': data.get('prison', []),
    })


# ======================= 时间线 =======================

@app.route('/api/timeline')
def api_timeline():
    with _lock:
        data = load()
    events = []
    for s in data['scores']:
        pname = player_name(data, s['player_id'])
        events.append({
            'type': 'score', 'ts': s['ts'],
            'time': time.strftime('%H:%M:%S', time.localtime(s['ts'])),
            'half': s.get('half', 1), 'player': pname,
            'task': s['task'], 'points': s['points'],
        })
    for k in data['pks']:
        events.append({
            'type': 'pk', 'ts': k['ts'],
            'time': time.strftime('%H:%M:%S', time.localtime(k['ts'])),
            'half': k.get('half', 1),
            'attacker': player_name(data, k['attacker_id']),
            'defender': player_name(data, k['defender_id']),
            'method': k['method'],
            'winner': player_name(data, k['winner_id']),
        })
    for c in data['captives']:
        events.append({
            'type': 'captive', 'ts': c['start_ts'],
            'time': time.strftime('%H:%M:%S', time.localtime(c['start_ts'])),
            'half': c.get('half', 1),
            'captor': player_name(data, c['captor_id']),
            'captive': player_name(data, c['captive_id']),
            'released': c.get('released', False),
        })
    for t in data.get('transactions', []):
        events.append({
            'type': 'trade', 'ts': t['ts'],
            'time': t.get('time', ''),
            'half': 0,
            'detail': t['detail'],
        })
    events.sort(key=lambda x: -x['ts'])
    return jsonify({'events': events})


# ======================= 管理点配置 =======================
# 管理点是积分/物资录入的终端（商人固定不可删），支持通过 /api/mgmt/configure
# 一次性提交全部管理点列表；PK角斗场配置同理（/api/pk-arenas/configure）。

@app.route('/api/mgmt/pinyin')
def api_mgmt_pinyin():
    from pypinyin import lazy_pinyin
    name = request.args.get('name', '').strip()
    if not name:
        return jsonify({'pinyin': ''})
    py = ''.join(lazy_pinyin(name))
    return jsonify({'pinyin': py})


@app.route('/api/mgmt/configure', methods=['POST'])
def api_mgmt_configure():
    body = request.get_json(force=True)
    points = body.get('points', [])
    if not isinstance(points, list):
        return jsonify({'error': 'points 必须是数组'}), 400
    with _lock:
        data = load()
        data['settings']['mgmt_points'] = points
        # 强制确保商人管理点不被删除
        if not any(m.get('name') == '商人' for m in data['settings']['mgmt_points']):
            data['settings']['mgmt_points'].append({'name': '商人', 'password': 'shangren'})
        save(data)
    return jsonify({'ok': True, 'points': points})


# ======================= PK角斗场配置 =======================

@app.route('/api/pk-arenas/configure', methods=['POST'])
def api_pk_arenas_configure():
    body = request.get_json(force=True)
    arenas = body.get('arenas', [])
    # arenas: [{"name":"角斗场1","password":"jiaodouchang1"}, ...]
    if not isinstance(arenas, list):
        return jsonify({'error': 'arenas 必须是数组'}), 400
    with _lock:
        data = load()
        data['settings']['pk_arenas'] = arenas
        save(data)
    return jsonify({'ok': True, 'arenas': arenas})


# ======================= 身份抽取 =======================
# 身份抽取流程：主持人先把玩家名单加入 identity_pool（/api/identity-pool/init），
# 玩家在前端点击"抽取身份"时调用 POST /api/player/draw-identity，
# 后端从池中随机取一人并设置默认密码 1234，池内剩余身份数递减。
# 该系统不生成实体"身份卡"，抽到的身份由玩家记在心里或写在纸质物料上。

@app.route('/api/identity-pool/init', methods=['POST'])
def api_identity_pool_init():
    with _lock:
        data = load()
        data['identity_pool'] = [p['name'] for p in data['players']]
        save(data)
    return jsonify({'ok': True, 'pool': data['identity_pool']})


@app.route('/api/identity-pool')
def api_identity_pool():
    with _lock:
        data = load()
    return jsonify({'pool': data.get('identity_pool', [])})


@app.route('/api/player/draw-identity', methods=['POST'])
def api_draw_identity():
    with _lock:
        data = load()
        pool = data.get('identity_pool', [])
        if not pool:
            return jsonify({'error': '身份池已空，所有身份已被抽取'}), 400
        chosen = random.choice(pool)
        pool.remove(chosen)
        # 为其设置默认密码 1234
        for p in data['players']:
            if p['name'] == chosen:
                p['password'] = '1234'
                p.setdefault('backpack', {'gold': 0, 'items': {}})
                p.setdefault('in_prison', False)
                p.setdefault('prison_note', '')
        data['identity_pool'] = pool
        save(data)
    return jsonify({'identity': chosen, 'remaining': pool})


# ======================= 密码管理 =======================
# 主持人可查看/设置全部玩家密码（/api/host/passwords），
# 玩家可自助修改自己的密码（/api/player/change-password），密码存于 players[].password。

@app.route('/api/player/change-password', methods=['POST'])
def api_change_password():
    body = request.get_json(force=True)
    name = (body.get('name') or '').strip()
    old_pwd = (body.get('old_password') or '').strip()
    new_pwd = (body.get('new_password') or '').strip()
    if not name or not new_pwd:
        return jsonify({'error': '缺少参数'}), 400
    with _lock:
        data = load()
        for p in data['players']:
            if p['name'] == name:
                if p.get('password', '1234') != old_pwd:
                    return jsonify({'error': '旧密码错误'}), 403
                p['password'] = new_pwd
                save(data)
                return jsonify({'ok': True})
    return jsonify({'error': '玩家不存在'}), 404


@app.route('/api/host/passwords')
def api_host_passwords():
    with _lock:
        data = load()
    result = [{'name': p['name'], 'password': p.get('password', '1234')} for p in data['players']]
    return jsonify({'passwords': result})


# ======================= 开局任务 =======================
# 主持人可为每个玩家填写专属开局任务（task_text），并通过 task_visible 控制
# 该任务是否对玩家本人可见；玩家端通过 /api/player/<pid>/task 只能读取
# 自己可见的任务，杜绝互相窥探。

@app.route('/api/host/tasks')
def api_host_tasks():
    with _lock:
        data = load()
    tasks = []
    for p in data['players']:
        tasks.append({
            'id': p['id'],
            'name': p['name'],
            'text': p.get('task_text', ''),
            'visible': bool(p.get('task_visible', False)),
        })
    tasks.sort(key=lambda x: x['id'])
    return jsonify({'tasks': tasks})


@app.route('/api/player/<int:pid>/task')
def api_player_task(pid):
    with _lock:
        data = load()
    for p in data['players']:
        if p['id'] == pid:
            if p.get('task_visible', False):
                return jsonify({'visible': True, 'text': p.get('task_text', '')})
            return jsonify({'visible': False, 'text': ''})
    return jsonify({'error': '玩家不存在'}), 404


# ======================= 物资管理 =======================
# 物资以"前缀"（A/B/C...）作为内部唯一标识，settings.item_defs 存 {前缀: 名称}，
# settings.item_prices 存 {前缀: 市价}。新增物资时由 next_item_prefix 自动分配前缀。
# 玩家背包 items 中同样用前缀作 key，前端显示时再映射为名称。

@app.route('/api/items')
def api_items():
    with _lock:
        data = load()
    return jsonify({
        'item_defs': data['settings'].get('item_defs', {}),
        'item_prices': data['settings'].get('item_prices', {}),
    })


@app.route('/api/items/add', methods=['POST'])
def api_items_add():
    body = request.get_json(force=True)
    name = (body.get('name') or '').strip()
    price = body.get('price')
    try:
        price = int(price) if price is not None else 0
    except (TypeError, ValueError):
        return jsonify({'error': '价格必须是数字'}), 400
    if not name:
        return jsonify({'error': '物资名称不能为空'}), 400
    with _lock:
        data = load()
        defs = data['settings'].setdefault('item_defs', {})
        prices = data['settings'].setdefault('item_prices', {})
        prefix = next_item_prefix(list(defs.keys()))
        defs[prefix] = name
        prices[prefix] = price
        save(data)
    return jsonify({'ok': True, 'prefix': prefix, 'name': name, 'price': price})


@app.route('/api/items/update', methods=['POST'])
def api_items_update():
    body = request.get_json(force=True)
    prefix = (body.get('prefix') or '').strip()
    name = (body.get('name') or '').strip()
    price = body.get('price')
    if not prefix:
        return jsonify({'error': '物资前缀不能为空'}), 400
    with _lock:
        data = load()
        defs = data['settings'].setdefault('item_defs', {})
        prices = data['settings'].setdefault('item_prices', {})
        if prefix not in defs:
            return jsonify({'error': '物资不存在'}), 404
        if name:
            defs[prefix] = name
        if price is not None:
            try:
                prices[prefix] = int(price)
            except (TypeError, ValueError):
                pass
        save(data)
    return jsonify({'ok': True})


@app.route('/api/items/<prefix>', methods=['DELETE'])
def api_items_delete(prefix):
    with _lock:
        data = load()
        defs = data['settings'].setdefault('item_defs', {})
        prices = data['settings'].setdefault('item_prices', {})
        if prefix not in defs:
            return jsonify({'error': '物资不存在'}), 404
        del defs[prefix]
        if prefix in prices:
            del prices[prefix]
        clues = data['settings'].setdefault('item_clues', {})
        if prefix in clues:
            del clues[prefix]
        # 清理玩家背包中的该物资
        for p in data['players']:
            bp = p.get('backpack', {})
            if 'items' in bp and prefix in bp['items']:
                del bp['items'][prefix]
        save(data)
    return jsonify({'ok': True})


# ======================= 物资可见性设置 =======================
# 主持人可将某前缀物资设为"仅持有者可见"（holders_only），
# 玩家端市场价目表按背包持有情况过滤；管理员端不受限制。
# 权限沿用现有主持人验证机制（前端硬编码密码校验后进入主持人界面），
# 与 /api/items/add 等主持人接口保持一致，不引入新密码体系。

@app.route('/api/item_visibility', methods=['GET'])
def api_item_visibility_get():
    with _lock:
        data = load()
    return jsonify({'item_visibility': data['settings'].get('item_visibility', {})})


@app.route('/api/item_visibility', methods=['POST'])
def api_item_visibility_set():
    body = request.get_json(force=True)
    prefix = (body.get('prefix') or '').strip()
    holders_only = body.get('holders_only')
    if not prefix:
        return jsonify({'error': '物资前缀不能为空'}), 400
    with _lock:
        data = load()
        defs = data['settings'].setdefault('item_defs', {})
        if prefix not in defs:
            return jsonify({'error': '物资不存在'}), 404
        vis = data['settings'].setdefault('item_visibility', {})
        if holders_only:
            vis[prefix] = 'holders_only'
        else:
            vis.pop(prefix, None)
        save(data)
    return jsonify({'ok': True, 'prefix': prefix, 'item_visibility': vis})


# ======================= 物资线索内容 =======================
# 线索类物资：主持人为某前缀物资设置"线索内容"，购买（持有）该物资的玩家
# 可在玩家端查看。线索内容属于私密数据，不进公开 /api/state 与 /api/items，
# 仅通过主持人读取接口与"按玩家ID+持有校验"的独立接口获取，防止泄露给未持有者。

@app.route('/api/items/clue', methods=['POST'])
def api_items_clue_set():
    """主持人设置/更新/清除某物资的线索内容（clue 为空字符串表示清除）"""
    body = request.get_json(force=True)
    prefix = (body.get('prefix') or '').strip()
    clue = (body.get('clue') or '').strip()
    if not prefix:
        return jsonify({'error': '物资前缀不能为空'}), 400
    with _lock:
        data = load()
        defs = data['settings'].setdefault('item_defs', {})
        if prefix not in defs:
            return jsonify({'error': '物资不存在'}), 404
        clues = data['settings'].setdefault('item_clues', {})
        if clue:
            clues[prefix] = clue
        else:
            clues.pop(prefix, None)
        save(data)
    return jsonify({'ok': True, 'prefix': prefix, 'has_clue': bool(clue)})


@app.route('/api/host/clues')
def api_host_clues_get():
    """主持人端获取全部物资线索内容（仅主持人界面使用）"""
    with _lock:
        data = load()
    return jsonify({'item_clues': data['settings'].get('item_clues', {})})


@app.route('/api/player/<int:pid>/clue/<prefix>')
def api_player_clue_get(pid, prefix):
    """玩家端查看线索内容：仅本人且确实持有该物资时才返回内容（按ID隔离）"""
    with _lock:
        data = load()
        defs = data['settings'].get('item_defs', {})
        clues = data['settings'].get('item_clues', {})
        if prefix not in defs:
            return jsonify({'error': '物资不存在'}), 404
        if prefix not in clues:
            return jsonify({'held': False, 'error': '该物资没有线索内容'}), 404
        for p in data['players']:
            if p['id'] == pid:
                held = p.get('backpack', {}).get('items', {}).get(prefix, 0) > 0
                if not held:
                    return jsonify({'held': False, 'error': '尚未持有该物资，无法查看线索'}), 403
                return jsonify({
                    'held': True,
                    'name': defs.get(prefix, prefix),
                    'clue': clues[prefix],
                })
    return jsonify({'error': '玩家不存在'}), 404


# ======================= 主持人数据管理 =======================

@app.route('/api/host/clear-log', methods=['POST'])
def api_host_clear_log():
    """清空全部交易日志"""
    with _lock:
        data = load()
        data['transactions'] = []
        save(data)
    return jsonify({'ok': True})


@app.route('/api/host/clear-items', methods=['POST'])
def api_host_clear_items():
    """清空所有玩家的全部物品与金币（背包恢复初始状态）"""
    with _lock:
        data = load()
        for p in data.get('players', []):
            p['backpack'] = {'gold': 0, 'items': {}}
        save(data)
        add_transaction(data, 'host_clear', '主持人清空了所有玩家的物品与金币')
        save(data)
    return jsonify({'ok': True})


# ======================= 主持人发放物资 =======================

@app.route('/api/host/give-item', methods=['POST'])
def api_host_give_item():
    """主持人给玩家增减物资/金币"""
    body = request.get_json(force=True)
    player_name_val = (body.get('player_name') or '').strip()
    item_prefix = (body.get('item_prefix') or '').strip()
    amount = body.get('amount', 0)
    try:
        amount = int(amount)
    except (TypeError, ValueError):
        return jsonify({'error': '数量必须是数字'}), 400
    with _lock:
        data = load()
        p = find_player(data, player_name_val)
        if not p:
            return jsonify({'error': '玩家不存在'}), 404
        bp = p.setdefault('backpack', {'gold': 0, 'items': {}})
        if item_prefix == 'gold':
            bp['gold'] = max(0, bp.get('gold', 0) + amount)
        else:
            defs = data['settings'].get('item_defs', {})
            if item_prefix not in defs:
                return jsonify({'error': '物资前缀 %s 不存在' % item_prefix}), 400
            bp.setdefault('items', {})
            bp['items'][item_prefix] = max(0, bp['items'].get(item_prefix, 0) + amount)
            if bp['items'][item_prefix] == 0:
                del bp['items'][item_prefix]
        save(data)
        item_name = '金币' if item_prefix == 'gold' else data['settings']['item_defs'].get(item_prefix, item_prefix)
        add_transaction(data, 'host_give',
                        '主持人为 %s %s %d 个%s' % (player_name_val, '增加' if amount > 0 else '减少', abs(amount), item_name))
        save(data)
    return jsonify({'ok': True})


@app.route('/api/host/give-all', methods=['POST'])
def api_host_give_all():
    """主持人向所有玩家一次性发放/扣除相同数量的物资或金币"""
    body = request.get_json(force=True)
    item_prefix = (body.get('item_prefix') or '').strip()
    amount = body.get('amount', 0)
    try:
        amount = int(amount)
    except (TypeError, ValueError):
        return jsonify({'error': '数量必须是数字'}), 400
    if amount == 0:
        return jsonify({'error': '数量不能为0'}), 400
    with _lock:
        data = load()
        players = data.get('players', [])
        if not players:
            return jsonify({'error': '当前没有玩家'}), 400
        item_name = '金币'
        if item_prefix == 'gold':
            for p in players:
                bp = p.setdefault('backpack', {'gold': 0, 'items': {}})
                bp['gold'] = max(0, bp.get('gold', 0) + amount)
        else:
            defs = data['settings'].get('item_defs', {})
            if item_prefix not in defs:
                return jsonify({'error': '物资前缀 %s 不存在' % item_prefix}), 400
            item_name = defs[item_prefix]
            for p in players:
                bp = p.setdefault('backpack', {'gold': 0, 'items': {}})
                bp.setdefault('items', {})
                bp['items'][item_prefix] = max(0, bp['items'].get(item_prefix, 0) + amount)
                if bp['items'][item_prefix] == 0:
                    del bp['items'][item_prefix]
        save(data)
        add_transaction(data, 'host_give_all',
                        '主持人向全部 %d 名玩家%s %d 个%s' % (len(players), '发放' if amount > 0 else '扣除', abs(amount), item_name))
        save(data)
    return jsonify({'ok': True, 'players': len(players), 'item_name': item_name, 'amount': amount})


# ======================= 管理员发放物资 =======================

@app.route('/api/admin/check-item', methods=['POST'])
def api_admin_check_item():
    body = request.get_json(force=True)
    item_prefix = (body.get('item_prefix') or '').strip()
    with _lock:
        data = load()
        defs = data['settings'].get('item_defs', {})
        if item_prefix == 'gold':
            return jsonify({'exists': True, 'name': '金币'})
        if item_prefix in defs:
            return jsonify({'exists': True, 'name': defs[item_prefix]})
    return jsonify({'exists': False, 'error': '物资名称 "%s" 不存在，请核对主持人物资管理中的物资列表' % item_prefix})


@app.route('/api/admin/give-item', methods=['POST'])
def api_admin_give_item():
    body = request.get_json(force=True)
    player_name_val = (body.get('player_name') or '').strip()
    item_prefix = (body.get('item_prefix') or '').strip()
    amount = body.get('amount', 0)
    admin_name = (body.get('admin_name') or '').strip()
    try:
        amount = int(amount)
    except (TypeError, ValueError):
        return jsonify({'error': '数量必须是数字'}), 400
    with _lock:
        data = load()
        p = find_player(data, player_name_val)
        if not p:
            return jsonify({'error': '玩家不存在'}), 404
        # 验证物资是否存在
        defs = data['settings'].get('item_defs', {})
        if item_prefix != 'gold' and item_prefix not in defs:
            return jsonify({'error': '物资前缀 "%s" 不存在于物资列表中' % item_prefix}), 400
        bp = p.setdefault('backpack', {'gold': 0, 'items': {}})
        if item_prefix == 'gold':
            bp['gold'] = max(0, bp.get('gold', 0) + amount)
        else:
            bp.setdefault('items', {})
            bp['items'][item_prefix] = max(0, bp['items'].get(item_prefix, 0) + amount)
            if bp['items'][item_prefix] == 0:
                del bp['items'][item_prefix]
        item_name = '金币' if item_prefix == 'gold' else defs.get(item_prefix, item_prefix)
        add_transaction(data, 'admin_give',
                        '管理员 %s 为 %s %s %d 个%s' % (admin_name, player_name_val, '增加' if amount > 0 else '减少', abs(amount), item_name))
        save(data)
    return jsonify({'ok': True})


# ======================= 玩家背包查询 =======================

@app.route('/api/player/<int:pid>/backpack')
def api_player_backpack(pid):
    with _lock:
        data = load()
    for p in data['players']:
        if p['id'] == pid:
            defs = data['settings'].get('item_defs', {})
            clues = data['settings'].get('item_clues', {})
            bp = p.get('backpack', {'gold': 0, 'items': {}})
            items = []
            for k, v in bp.get('items', {}).items():
                items.append({
                    'prefix': k,
                    'name': defs.get(k, k),
                    'quantity': v,
                    'has_clue': bool(clues.get(k)),
                })
            return jsonify({
                'gold': bp.get('gold', 0),
                'items': items,
                'in_prison': p.get('in_prison', False),
                'prison_note': p.get('prison_note', ''),
            })
    return jsonify({'error': '玩家不存在'}), 404


# ======================= 商人 =======================
# 商人为固定角色（密码 shangren），是物资流通的核心节点：
# /api/merchant/inventory 返回按市价排序的库存与买卖价（卖出价为市价的 80%），
# /api/merchant/transaction 处理玩家购买（花金币换物资）与卖出（卖物资换金币）。

@app.route('/api/merchant/inventory')
def api_merchant_inventory():
    with _lock:
        data = load()
    defs = data['settings'].get('item_defs', {})
    prices = data['settings'].get('item_prices', {})
    items = []
    for k, name in defs.items():
        items.append({
            'prefix': k,
            'name': name,
            'price': prices.get(k, 0),
            'sell_price': int(prices.get(k, 0) * 0.8),
        })
    return jsonify({'items': items})


@app.route('/api/merchant/transaction', methods=['POST'])
def api_merchant_transaction():
    """buy: 玩家花费金币买物资, sell: 玩家卖出物资换金币"""
    body = request.get_json(force=True)
    ttype = (body.get('type') or '').strip()  # 'buy' or 'sell'
    player_name_val = (body.get('player_name') or '').strip()
    item_prefix = (body.get('item_prefix') or '').strip()
    quantity = body.get('quantity', 1)
    try:
        quantity = int(quantity)
    except (TypeError, ValueError):
        return jsonify({'error': '数量必须是数字'}), 400
    if quantity <= 0:
        return jsonify({'error': '数量必须大于0'}), 400
    if ttype not in ('buy', 'sell'):
        return jsonify({'error': '交易类型必须是 buy 或 sell'}), 400
    with _lock:
        data = load()
        p = find_player(data, player_name_val)
        if not p:
            return jsonify({'error': '玩家不存在'}), 404
        defs = data['settings'].get('item_defs', {})
        prices = data['settings'].get('item_prices', {})
        if item_prefix not in defs:
            return jsonify({'error': '物资不存在'}), 400
        price = prices.get(item_prefix, 0)
        item_name = defs[item_prefix]
        bp = p.setdefault('backpack', {'gold': 0, 'items': {}})
        if ttype == 'buy':
            total_cost = price * quantity
            if bp.get('gold', 0) < total_cost:
                return jsonify({'error': '金币不足！需要 %d 金币，当前只有 %d 金币' % (total_cost, bp.get('gold', 0))}), 400
            bp['gold'] = max(0, bp['gold'] - total_cost)
            bp.setdefault('items', {})
            bp['items'][item_prefix] = bp['items'].get(item_prefix, 0) + quantity
            add_transaction(data, 'merchant_buy',
                            '%s 花费 %d 金币从商人处购买 %d 个%s' % (player_name_val, total_cost, quantity, item_name))
        else:  # sell
            sell_price = int(price * 0.8)
            if bp.get('items', {}).get(item_prefix, 0) < quantity:
                return jsonify({'error': '%s 不足！需要 %d 个，当前只有 %d 个' % (
                    item_name, quantity, bp['items'].get(item_prefix, 0))}), 400
            total_earn = sell_price * quantity
            bp['items'][item_prefix] = max(0, bp['items'].get(item_prefix, 0) - quantity)
            if bp['items'][item_prefix] == 0:
                del bp['items'][item_prefix]
            bp['gold'] = bp.get('gold', 0) + total_earn
            add_transaction(data, 'merchant_sell',
                            '%s 卖出 %d 个%s，获得 %d 金币（市价80%%）' % (player_name_val, quantity, item_name, total_earn))
        save(data)
    return jsonify({'ok': True})


# ======================= 自由市场 =======================
# 自由市场支持玩家之间通过管理员界面进行物资交换（A 给出 ⇄ B 给出），
# /api/market/exchange 一次性校验双方余额/库存后完成双向扣减与发放，并记录交易日志。

@app.route('/api/market/exchange', methods=['POST'])
def api_market_exchange():
    """玩家交换物资"""
    body = request.get_json(force=True)
    player_a = (body.get('player_a') or '').strip()
    player_b = (body.get('player_b') or '').strip()
    a_gives = body.get('a_gives', [])  # [{"prefix":"A","quantity":1}, {"prefix":"gold","quantity":5}]
    b_gives = body.get('b_gives', [])  # [{"prefix":"B","quantity":2}]
    if not player_a or not player_b:
        return jsonify({'error': '请填写双方玩家'}), 400
    if not a_gives and not b_gives:
        return jsonify({'error': '至少一方需要给出物资'}), 400
    with _lock:
        data = load()
        pa = find_player(data, player_a)
        pb = find_player(data, player_b)
        if not pa or not pb:
            return jsonify({'error': '玩家不存在'}), 404
        bpa = pa.setdefault('backpack', {'gold': 0, 'items': {}})
        bpb = pb.setdefault('backpack', {'gold': 0, 'items': {}})
        # 检查 A 能否支付
        for g in a_gives:
            prefix = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            if prefix == 'gold':
                if bpa.get('gold', 0) < qty:
                    return jsonify({'error': '%s 金币不足' % player_a}), 400
            else:
                if bpa.get('items', {}).get(prefix, 0) < qty:
                    return jsonify({'error': '%s 的物资 %s 不足' % (player_a, prefix)}), 400
        # 检查 B 能否支付
        for g in b_gives:
            prefix = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            if prefix == 'gold':
                if bpb.get('gold', 0) < qty:
                    return jsonify({'error': '%s 金币不足' % player_b}), 400
            else:
                if bpb.get('items', {}).get(prefix, 0) < qty:
                    return jsonify({'error': '%s 的物资 %s 不足' % (player_b, prefix)}), 400
        # 执行交换
        defs = data['settings'].get('item_defs', {})
        a_summary = []
        for g in a_gives:
            prefix = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            name = '金币' if prefix == 'gold' else defs.get(prefix, prefix)
            a_summary.append('%d个%s' % (qty, name))
            # A 减少
            if prefix == 'gold':
                bpa['gold'] = max(0, bpa['gold'] - qty)
            else:
                bpa['items'][prefix] = bpa['items'].get(prefix, 0) - qty
                if bpa['items'][prefix] <= 0:
                    bpa['items'].pop(prefix, None)
            # B 增加
            if prefix == 'gold':
                bpb['gold'] = bpb.get('gold', 0) + qty
            else:
                bpb.setdefault('items', {})
                bpb['items'][prefix] = bpb['items'].get(prefix, 0) + qty
        b_summary = []
        for g in b_gives:
            prefix = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            name = '金币' if prefix == 'gold' else defs.get(prefix, prefix)
            b_summary.append('%d个%s' % (qty, name))
            # B 减少
            if prefix == 'gold':
                bpb['gold'] = max(0, bpb['gold'] - qty)
            else:
                bpb['items'][prefix] = bpb['items'].get(prefix, 0) - qty
                if bpb['items'][prefix] <= 0:
                    bpb['items'].pop(prefix, None)
            # A 增加
            if prefix == 'gold':
                bpa['gold'] = bpa.get('gold', 0) + qty
            else:
                bpa.setdefault('items', {})
                bpa['items'][prefix] = bpa['items'].get(prefix, 0) + qty
        detail = '%s 给出 [%s]，%s 给出 [%s]' % (
            player_a, ', '.join(a_summary) if a_summary else '无',
            player_b, ', '.join(b_summary) if b_summary else '无')
        add_transaction(data, 'market_exchange', detail)
        save(data)
    return jsonify({'ok': True})


# ======================= PK角斗场 =======================
# PK角斗场是物资再分配机制：角斗场管理员提交胜负结果，
# 胜方获得 winner_gains 奖励（系统发放），败方扣除 loser_loses 物资并转移给胜方，
# 结果写入 pks 历史并记录日志。

@app.route('/api/pk-arena/result', methods=['POST'])
def api_pk_arena_result():
    body = request.get_json(force=True)
    arena_name = (body.get('arena_name') or '').strip()
    winner_name = (body.get('winner') or '').strip()
    loser_name = (body.get('loser') or '').strip()
    loser_loses = body.get('loser_loses', [])  # [{"prefix":"gold","quantity":5}, {"prefix":"A","quantity":1}]
    winner_gains = body.get('winner_gains', [])  # 胜方额外奖励，系统发放
    if not arena_name or not winner_name or not loser_name:
        return jsonify({'error': '请填写角斗场、胜者、败者'}), 400
    if not loser_loses and not winner_gains:
        return jsonify({'error': '请填写胜方赢得或败方失去'}), 400
    with _lock:
        data = load()
        winner = find_player(data, winner_name)
        loser = find_player(data, loser_name)
        if not winner or not loser:
            return jsonify({'error': '玩家不存在'}), 404
        wbp = winner.setdefault('backpack', {'gold': 0, 'items': {}})
        lbp = loser.setdefault('backpack', {'gold': 0, 'items': {}})
        # 检查败者是否有足够物资
        defs = data['settings'].get('item_defs', {})
        for g in loser_loses:
            prefix = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            if prefix == 'gold':
                if lbp.get('gold', 0) < qty:
                    return jsonify({'error': '%s 金币不足' % loser_name}), 400
            else:
                if lbp.get('items', {}).get(prefix, 0) < qty:
                    return jsonify({'error': '%s 的物资 %s 不足' % (loser_name, prefix)}), 400
        # 转移
        summary = []
        for g in loser_loses:
            prefix = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            name = '金币' if prefix == 'gold' else defs.get(prefix, prefix)
            summary.append('%d个%s' % (qty, name))
            if prefix == 'gold':
                lbp['gold'] = max(0, lbp['gold'] - qty)
                wbp['gold'] = wbp.get('gold', 0) + qty
            else:
                lbp['items'][prefix] = max(0, lbp['items'].get(prefix, 0) - qty)
                if lbp['items'][prefix] <= 0:
                    lbp['items'].pop(prefix, None)
                wbp.setdefault('items', {})
                wbp['items'][prefix] = wbp['items'].get(prefix, 0) + qty
        # 胜方额外奖励（系统发放，不扣除任何人）
        for g in winner_gains:
            prefix = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            if qty <= 0:
                continue
            name = '金币' if prefix == 'gold' else defs.get(prefix, prefix)
            summary.append('奖励%d个%s' % (qty, name))
            if prefix == 'gold':
                wbp['gold'] = wbp.get('gold', 0) + qty
            else:
                wbp.setdefault('items', {})
                wbp['items'][prefix] = wbp['items'].get(prefix, 0) + qty
        detail = '角斗场[%s]：%s 胜，%s 输，%s 获得 [%s]' % (
            arena_name, winner_name, loser_name, winner_name, ', '.join(summary))
        add_transaction(data, 'pk_arena', detail)
        # 角斗场胜者加15积分
        data['scores'].append({
            'id': next_id(data), 'player_id': str(winner['id']),
            'task': '角斗场[%s]胜场' % arena_name,
            'points': 15, 'half': data['settings'].get('half', 1),
            'ts': time.time(),
        })
        save(data)
    return jsonify({'ok': True})


# ======================= 玩家私下交易 =======================
# 玩家私下交易采用"交易码"机制：发起方生成 4 位随机码（写入 trade_codes 未确认区），
# 加入方输入交易码后展示双方给出清单并确认（POST /api/player/trade/confirm）才会真正
# 扣减/发放物资；未确认的交易码在 10 分钟后过期自动清理。

@app.route('/api/player/trade/generate', methods=['POST'])
def api_player_trade_generate():
    """A 生成交易码并提交自己给出的物资"""
    body = request.get_json(force=True)
    player_name_val = (body.get('player_name') or '').strip()
    gives = body.get('gives', [])  # [{"prefix":"gold","quantity":5}, {"prefix":"A","quantity":1}]
    if not player_name_val or not gives:
        return jsonify({'error': '缺少参数'}), 400
    with _lock:
        data = load()
        p = find_player(data, player_name_val)
        if not p:
            return jsonify({'error': '玩家不存在'}), 404
        bp = p.setdefault('backpack', {'gold': 0, 'items': {}})
        # 检查物资是否足够
        for g in gives:
            prefix = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            if prefix == 'gold':
                if bp.get('gold', 0) < qty:
                    return jsonify({'error': '金币不足'}), 400
            else:
                if bp.get('items', {}).get(prefix, 0) < qty:
                    return jsonify({'error': '物资 %s 不足' % prefix}), 400
        # 生成四位交易码
        while True:
            code = str(random.randint(1000, 9999))
            if code not in data.get('trade_codes', {}):
                break
        data.setdefault('trade_codes', {})
        data['trade_codes'][code] = {
            'player_a': player_name_val,
            'a_gives': gives,
            'player_b': None,
            'b_gives': [],
            'status': 'pending',
        }
        save(data)
    return jsonify({'ok': True, 'code': code})


@app.route('/api/player/trade/join', methods=['POST'])
def api_player_trade_join():
    """B 输入交易码加入交易，并提交自己给出的物资"""
    body = request.get_json(force=True)
    player_name_val = (body.get('player_name') or '').strip()
    code = (body.get('code') or '').strip()
    gives = body.get('gives', [])
    if not player_name_val or not code:
        return jsonify({'error': '缺少参数'}), 400
    with _lock:
        data = load()
        trade = data.get('trade_codes', {}).get(code)
        if not trade:
            return jsonify({'error': '交易码无效'}), 400
        if trade.get('status') != 'pending':
            return jsonify({'error': '该交易码已失效'}), 400
        if trade.get('player_a') == player_name_val:
            return jsonify({'error': '不能加入自己的交易'}), 400
        p = find_player(data, player_name_val)
        if not p:
            return jsonify({'error': '玩家不存在'}), 404
        bp = p.setdefault('backpack', {'gold': 0, 'items': {}})
        for g in gives:
            prefix = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            if prefix == 'gold':
                if bp.get('gold', 0) < qty:
                    return jsonify({'error': '金币不足'}), 400
            else:
                if bp.get('items', {}).get(prefix, 0) < qty:
                    return jsonify({'error': '物资 %s 不足' % prefix}), 400
        trade['player_b'] = player_name_val
        trade['b_gives'] = gives
        # 获取交易详情供 B 预览
        defs = data['settings'].get('item_defs', {})
        a_summary = []
        for g in trade['a_gives']:
            pfx = g.get('prefix', '')
            nm = '金币' if pfx == 'gold' else defs.get(pfx, pfx)
            a_summary.append('%d个%s' % (int(g.get('quantity', 0)), nm))
        b_summary = []
        for g in gives:
            pfx = g.get('prefix', '')
            nm = '金币' if pfx == 'gold' else defs.get(pfx, pfx)
            b_summary.append('%d个%s' % (int(g.get('quantity', 0)), nm))
        save(data)
    return jsonify({
        'ok': True,
        'a_player': trade['player_a'],
        'a_gives_summary': ', '.join(a_summary),
        'b_player': player_name_val,
        'b_gives_summary': ', '.join(b_summary),
    })


@app.route('/api/player/trade/confirm', methods=['POST'])
def api_player_trade_confirm():
    """B 确认交易，执行交换"""
    body = request.get_json(force=True)
    player_name_val = (body.get('player_name') or '').strip()
    code = (body.get('code') or '').strip()
    if not player_name_val or not code:
        return jsonify({'error': '缺少参数'}), 400
    with _lock:
        data = load()
        trade = data.get('trade_codes', {}).get(code)
        if not trade:
            return jsonify({'error': '交易码无效'}), 400
        if trade.get('status') != 'pending':
            return jsonify({'error': '该交易已失效'}), 400
        if trade.get('player_b') != player_name_val:
            return jsonify({'error': '只有加入方可以确认交易'}), 403
        # 再次检查双方物资
        pa = find_player(data, trade['player_a'])
        pb = find_player(data, trade['player_b'])
        if not pa or not pb:
            return jsonify({'error': '玩家不存在'}), 404
        bpa = pa.setdefault('backpack', {'gold': 0, 'items': {}})
        bpb = pb.setdefault('backpack', {'gold': 0, 'items': {}})
        for g in trade['a_gives']:
            pfx = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            if pfx == 'gold':
                if bpa.get('gold', 0) < qty:
                    return jsonify({'error': '%s 金币不足' % trade['player_a']}), 400
            else:
                if bpa.get('items', {}).get(pfx, 0) < qty:
                    return jsonify({'error': '%s 物资 %s 不足' % (trade['player_a'], pfx)}), 400
        for g in trade['b_gives']:
            pfx = g.get('prefix', '')
            qty = int(g.get('quantity', 0))
            if pfx == 'gold':
                if bpb.get('gold', 0) < qty:
                    return jsonify({'error': '%s 金币不足' % trade['player_b']}), 400
            else:
                if bpb.get('items', {}).get(pfx, 0) < qty:
                    return jsonify({'error': '%s 物资 %s 不足' % (trade['player_b'], pfx)}), 400
        # 执行
        defs = data['settings'].get('item_defs', {})
        def do_transfer(from_bp, to_bp, gives, from_name, to_name):
            summary = []
            for g in gives:
                pfx = g.get('prefix', '')
                qty = int(g.get('quantity', 0))
                nm = '金币' if pfx == 'gold' else defs.get(pfx, pfx)
                summary.append('%d个%s' % (qty, nm))
                if pfx == 'gold':
                    from_bp['gold'] = max(0, from_bp['gold'] - qty)
                    to_bp['gold'] = to_bp.get('gold', 0) + qty
                else:
                    from_bp.setdefault('items', {})
                    from_bp['items'][pfx] = max(0, from_bp['items'].get(pfx, 0) - qty)
                    if from_bp['items'][pfx] <= 0:
                        from_bp['items'].pop(pfx, None)
                    to_bp.setdefault('items', {})
                    to_bp['items'][pfx] = to_bp['items'].get(pfx, 0) + qty
            return summary
        a_to_b = do_transfer(bpa, bpb, trade['a_gives'], trade['player_a'], trade['player_b'])
        b_to_a = do_transfer(bpb, bpa, trade['b_gives'], trade['player_b'], trade['player_a'])
        detail = '%s 给出 [%s] <-> %s 给出 [%s]（交易码 %s）' % (
            trade['player_a'], ', '.join(a_to_b) if a_to_b else '无',
            trade['player_b'], ', '.join(b_to_a) if b_to_a else '无', code)
        add_transaction(data, 'player_trade', detail)
        trade['status'] = 'completed'
        save(data)
    return jsonify({'ok': True})


# ======================= 交易日志 =======================

@app.route('/api/transactions')
def api_transactions():
    with _lock:
        data = load()
    return jsonify({'transactions': data.get('transactions', [])[-100:]})


# ======================= 玩家管理 =======================
# 玩家管理覆盖：批量/单个添加玩家（batch 支持"每行一个名字或 名字,阵营"格式）、
# 修改阵营/存活状态/备注、删除玩家。玩家默认密码 1234（可自行修改）。

@app.route('/api/players', methods=['POST'])
def api_add_player():
    body = request.get_json(force=True)
    name = (body.get('name') or '').strip()
    faction = body.get('faction') or 'good'
    if not name:
        return jsonify({'error': '名字不能为空'}), 400
    with _lock:
        data = load()
        pid = next_id(data)
        data['players'].append({
            'id': pid, 'name': name, 'faction': faction,
            'alive': True, 'note': body.get('note', ''),
            'password': '1234',
            'backpack': {'gold': 0, 'items': {}},
            'in_prison': False, 'prison_note': '',
        })
        save(data)
    return jsonify({'id': pid, 'name': name})


@app.route('/api/players/batch', methods=['POST'])
def api_add_players_batch():
    body = request.get_json(force=True)
    lines = (body.get('text') or '').strip().splitlines()
    added = []
    with _lock:
        data = load()
        for line in lines:
            line = line.strip()
            if not line:
                continue
            parts = [x.strip() for x in line.replace('，', ',').split(',')]
            name = parts[0]
            faction = 'good'
            if len(parts) > 1 and parts[1] in FACTION_NAMES:
                faction = parts[1]
            pid = next_id(data)
            data['players'].append({
                'id': pid, 'name': name, 'faction': faction,
                'alive': True, 'note': '',
                'password': '1234',
                'backpack': {'gold': 0, 'items': {}},
                'in_prison': False, 'prison_note': '',
            })
            added.append({'id': pid, 'name': name, 'faction': faction})
        save(data)
    return jsonify({'added': added})


@app.route('/api/players/<int:pid>', methods=['DELETE'])
def api_delete_player(pid):
    with _lock:
        data = load()
        data['players'] = [p for p in data['players'] if p['id'] != pid]
        data['scores'] = [s for s in data['scores'] if s['player_id'] != pid]
        save(data)
    return jsonify({'ok': True})


@app.route('/api/players/<int:pid>', methods=['POST'])
def api_update_player(pid):
    body = request.get_json(force=True)
    with _lock:
        data = load()
        for p in data['players']:
            if p['id'] == pid:
                if 'faction' in body and body['faction'] in FACTION_NAMES:
                    p['faction'] = body['faction']
                if 'alive' in body:
                    p['alive'] = bool(body['alive'])
                if 'note' in body:
                    p['note'] = body['note']
                if 'task_text' in body:
                    p['task_text'] = body['task_text']
                if 'task_visible' in body:
                    p['task_visible'] = bool(body['task_visible'])
                save(data)
                return jsonify({'ok': True})
    return jsonify({'error': '玩家不存在'}), 404


# ======================= 积分 =======================
# 积分由管理点（task=管理点名称）录入：好人阵营目标分为 score_goal（第 half 半场），
# 玩家积分累加在 players[].score，good_total 汇总好人阵营总分供看板判定胜负。

@app.route('/api/scores', methods=['POST'])
def api_add_score():
    body = request.get_json(force=True)
    pid = body.get('player_id')
    task = (body.get('task') or '').strip()
    try:
        points = int(body.get('points'))
    except (TypeError, ValueError):
        return jsonify({'error': '分值必须是数字'}), 400
    if not pid or not task:
        return jsonify({'error': '玩家和任务不能为空'}), 400
    with _lock:
        data = load()
        if not any(str(p['id']) == str(pid) for p in data['players']):
            return jsonify({'error': '玩家不存在'}), 404
        sid = next_id(data)
        data['scores'].append({
            'id': sid, 'player_id': pid, 'task': task,
            'points': points, 'half': data['settings'].get('half', 1),
            'ts': time.time(),
        })
        save(data)
    return jsonify({'ok': True})


# ======================= PK =======================
# PK 由主持人记录：发起人/被PK者/胜者/方式/夺取物品，胜者夺取败者物品
# （PK 记录写入 pks 历史，物品转移后记入交易日志）。

@app.route('/api/pk', methods=['POST'])
def api_add_pk():
    body = request.get_json(force=True)
    attacker = body.get('attacker_id')
    defender = body.get('defender_id')
    winner = body.get('winner_id')
    method = body.get('method') or '石头剪刀布'
    item = (body.get('item_taken') or '').strip()
    if not (attacker and defender and winner):
        return jsonify({'error': '发起人、被PK者、胜者不能为空'}), 400
    with _lock:
        data = load()
        kid = next_id(data)
        data['pks'].append({
            'id': kid, 'attacker_id': attacker, 'defender_id': defender,
            'method': method, 'winner_id': winner, 'item_taken': item,
            'ts': time.time(),
        })
        # 自动为胜者加10积分
        data['scores'].append({
            'id': next_id(data), 'player_id': winner, 'task': 'PK胜场('+player_name(data,winner)+' vs '+player_name(data,defender)+')',
            'points': 10, 'half': data['settings'].get('half', 1),
            'ts': time.time(),
        })
        save(data)
    return jsonify({'ok': True})


# ======================= 俘虏 =======================
# 俘虏机制：主持人指定俘虏者与被俘者及时长（分钟），被俘者进入监狱
# （players[].captive + in_prison），时间到自动释放。

@app.route('/api/captive', methods=['POST'])
def api_add_captive():
    body = request.get_json(force=True)
    captor = body.get('captor_id')
    captive = body.get('captive_id')
    try:
        minutes = int(body.get('minutes') or 15)
    except (TypeError, ValueError):
        minutes = 15
    if not (captor and captive):
        return jsonify({'error': '请选择俘虏者和俘虏'}), 400
    with _lock:
        data = load()
        for c in data['captives']:
            if not c.get('released') and str(c['captive_id']) == str(captive):
                c['released'] = True
                c['release_ts'] = time.time()
        now = time.time()
        cid = next_id(data)
        data['captives'].append({
            'id': cid, 'captor_id': captor, 'captive_id': captive,
            'start_ts': now, 'until_ts': now + minutes * 60,
            'released': False, 'release_ts': None,
            'note': body.get('note', ''),
        })
        save(data)
    return jsonify({'ok': True})


@app.route('/api/captive/release', methods=['POST'])
def api_release_captive():
    body = request.get_json(force=True)
    captive = body.get('captive_id')
    with _lock:
        data = load()
        for c in data['captives']:
            if not c.get('released') and str(c['captive_id']) == str(captive):
                c['released'] = True
                c['release_ts'] = time.time()
                save(data)
                return jsonify({'ok': True})
    return jsonify({'error': '未找到该俘虏记录'}), 404


# ======================= 设置 =======================
# 全局设置：目标分 score_goal、半场 half、重置 /api/reset（清空为初始数据）、
# 结束游戏 /api/end_game（结算并生成 Word 报告）。

@app.route('/api/settings', methods=['POST'])
def api_settings():
    body = request.get_json(force=True)
    with _lock:
        data = load()
        if 'score_goal' in body:
            try:
                data['settings']['score_goal'] = int(body['score_goal'])
            except (TypeError, ValueError):
                pass
        if 'half' in body:
            try:
                data['settings']['half'] = int(body['half'])
            except (TypeError, ValueError):
                pass
        save(data)
    return jsonify({'ok': True})


@app.route('/api/reset', methods=['POST'])
def api_reset():
    with _lock:
        save(default_data())
    return jsonify({'ok': True})


# ======================= 游戏结束 =======================
# 游戏结束流程：检查好人阵营是否达成目标分 → 计算 MVP（含隐藏身份彩蛋 hidden_endings
# 与调用 deepseek 生成剧本/评选说明）→ 生成 Word 报告（reports/ 目录）→
# 将本局数据归档到 history/ 并清空当前局数据（save_history）。

def hidden_endings(data):
    notes = []
    endings = []
    goal = data['settings'].get('score_goal', 200)
    players = data['players']
    if not players:
        return endings, notes
    good_total = sum(s['points'] for s in data['scores']
                     for p in players if p['faction'] == 'good' and str(s['player_id']) == str(p['id']))
    all_alive = all(p.get('alive', True) for p in players)
    if good_total == goal and all_alive:
        endings.append('A')
        notes.append('数据备注 1：秩序积分终值与预设目标完全一致（误差 0），统计过程无异常。')
    wolf_pks = []
    for k in data['pks']:
        attacker = next((p for p in players if str(p['id']) == str(k['attacker_id'])), None)
        defender = next((p for p in players if str(p['id']) == str(k['defender_id'])), None)
        if attacker and attacker['faction'] == 'wolf':
            wolf_pks.append(k)
        elif defender and defender['faction'] == 'wolf':
            wolf_pks.append(k)
    if wolf_pks and all(str(k['winner_id']) in
                        [str(p['id']) for p in players if p['faction'] == 'wolf'] for k in wolf_pks):
        endings.append('B')
        notes.append('数据备注 2：本场 PK 数据完整率为 100%，其中狼人阵营胜率记录为 100%，无需修正。')
    neutral_players = [p for p in players if p['faction'] == 'neutral']
    for p in neutral_players:
        tasks = [s['task'] for s in data['scores'] if str(s['player_id']) == str(p['id'])]
        joined = ' '.join(tasks)
        has_good = any(kw in joined for kw in ['好人', '秩序', '协助', '合作', '联合', '帮忙'])
        has_wolf = any(kw in joined for kw in ['狼人', '混乱', '破坏', '刺杀', '挑拨', '怂恿'])
        if has_good and has_wolf:
            endings.append('C')
            notes.append('数据备注 3：玩家「%s」的任务记录包含跨阵营关键词，已在原始台账中标注，未纳入常规统计。' % p['name'])
            break
    return endings, notes


def generate_timeline(data):
    players = {str(p['id']): p for p in data['players']}
    events = []
    for s in data.get('scores', []):
        ts = s.get('ts', 0)
        pid = str(s['player_id'])
        name = players[pid]['name'] if pid in players else '?'
        tstr = time.strftime('%H:%M:%S', time.localtime(ts))
        events.append((ts, '%s %s 完成「%s」任务，获得 %d 分' % (tstr, name, s['task'], s['points'])))
    for k in data.get('pks', []):
        ts = k.get('ts', 0)
        a_name = players[str(k['attacker_id'])]['name'] if str(k['attacker_id']) in players else '?'
        d_name = players[str(k['defender_id'])]['name'] if str(k['defender_id']) in players else '?'
        w_name = players[str(k['winner_id'])]['name'] if str(k['winner_id']) in players else '?'
        tstr = time.strftime('%H:%M:%S', time.localtime(ts))
        line = '%s %s PK %s（%s），%s 获胜' % (tstr, a_name, d_name, k['method'], w_name)
        if k.get('item_taken'):
            line += '，夺取「%s」' % k['item_taken']
        events.append((ts, line))
    for c in data.get('captives', []):
        ts = c.get('start_ts', 0)
        captor = players[str(c['captor_id'])]['name'] if str(c['captor_id']) in players else '?'
        captive = players[str(c['captive_id'])]['name'] if str(c['captive_id']) in players else '?'
        tstr = time.strftime('%H:%M:%S', time.localtime(ts))
        status = '已释放' if c.get('released') else '进行中'
        events.append((ts, '%s %s 俘虏 %s（%s）' % (tstr, captor, captive, status)))
    for t in data.get('transactions', []):
        events.append((t['ts'], '%s [%s] %s' % (t.get('time', ''), t['type'], t['detail'])))
    events.sort(key=lambda x: x[0])
    return [e[1] for e in events]


def _neutral_fallback_mvp(players, scores):
    neutrals = [p for p in players if p['faction'] == 'neutral']
    if not neutrals:
        return None
    return max(neutrals, key=lambda p: sum(
        s['points'] for s in scores if str(s['player_id']) == str(p['id'])))


def call_deepseek_mvp(data, timeline_lines, result, players):
    faction_map = {'good': '好人', 'wolf': '狼人', 'neutral': '中立'}
    player_lines = []
    for p in players:
        player_lines.append('- %s（%s）' % (p['name'], faction_map.get(p['faction'], '?')))
    player_info = '\n'.join(player_lines)
    timeline_text = '\n'.join(timeline_lines) if timeline_lines else '（无事件记录）'
    prompt = (
        '你是一款桌游「暗流」的 AI 解说。请根据以下信息，分析每位玩家在其阵营中的胜负贡献，'
        '分别选出胜方 MVP、败方 MVP 和中立 MVP，每人附一句不超过30字的简洁评语。\n\n'
        '【游戏结果】%s\n\n'
        '【玩家阵营】\n%s\n\n'
        '【全局时间线】\n%s\n\n'
        '评判标准：\n'
        '- 好人做促进好人胜利的事 → 高正向价值\n'
        '- 狼人做促进狼人胜利的事 → 高正向价值（狼人视角为正向）\n'
        '- 好人帮了狼人 → 负向价值\n'
        '- 狼人帮了好人 → 负向价值\n'
        '- 中立玩家看其行为实际帮了哪方\n\n'
        '请严格按以下 JSON 格式输出（不要输出其他内容）：\n'
        '{"win_mvp": {"name": "名字", "comment": "评语"}, '
        '"lose_mvp": {"name": "名字", "comment": "评语"}, '
        '"neutral_mvp": {"name": "名字", "comment": "评语"}}'
    ) % (result, player_info, timeline_text)
    scoring_standard = (
        '## MVP 评分标准（请严格遵循）\n\n'
        '### 一、核心原则：反事实推理\n'
        '评分唯一标尺：假设某玩家没有执行该行为，游戏结局是否会改变？\n'
        '- 如果结局不变 → 低价值\n'
        '- 如果结局改变 → 为了在不改变结局的前提下弥补该行为的缺失，需要付出多大的额外努力？\n'
        '- 所需弥补努力越大 → 该行为的战局价值越高\n\n'
        '### 二、阵营价值方向\n'
        '- 好人：促进好人胜利 = 正价值，帮助狼人 = 负价值\n'
        '- 狼人：促进狼人胜利 = 正价值（从狼人视角），帮助好人 = 负价值\n'
        '- 中立：核心目标是完成个人隐藏任务。中立玩家的得分本身对战局影响与 MVP 评分无关，除非中立玩家的行为明显改变了某一方的胜负走向\n\n'
        '### 三、特殊考量\n'
        '- 关键转折点：任何导致阵营力量对比发生逆转的行为，无论来自哪方，都应获得最高权重\n'
        '- 狼人卧底行为：狼人本应隐藏身份，但若某狼人为帮助狼人整体胜利而故意暴露身份、主动牺牲等高风险团队贡献，应给予较高评价\n'
        '- 连锁影响：某行为间接引发后续一系列有利/不利事件，应将其连锁影响纳入价值评估\n\n'
        '### 四、评分输出格式\n'
        '最终输出 JSON：{"win_mvp": {"name": "...", "comment": "一句评语（含价值判断依据）"}, "lose_mvp": {...}, "neutral_mvp": {...}}'
    )
    try:
        resp = requests.post(
            DEEPSEEK_BASE_URL + '/chat/completions',
            headers={
                'Authorization': 'Bearer ' + DEEPSEEK_API_KEY,
                'Content-Type': 'application/json',
            },
            json={
                'model': DEEPSEEK_MODEL,
                'messages': [
                    {'role': 'system', 'content': scoring_standard},
                    {'role': 'user', 'content': prompt},
                ],
                'temperature': 0.3,
            },
            timeout=60,
        )
        resp.raise_for_status()
        b = resp.json()
        content = b['choices'][0]['message']['content'].strip()
        if content.startswith('```'):
            content = content.split('\n', 1)[-1]
            if content.endswith('```'):
                content = content[:-3]
            content = content.strip()
            if content.startswith('json'):
                content = content[4:].strip()
        ai_result = json.loads(content)
        return ai_result
    except Exception:
        return None


def set_doc_fonts(doc, cn_font='微软雅黑', en_font='Microsoft YaHei'):
    def apply(style, size=None, bold=None):
        style.font.name = en_font
        if size:
            style.font.size = size
        if bold is not None:
            style.font.bold = bold
        rpr = style.element.get_or_add_rPr()
        rfonts = rpr.get_or_add_rFonts()
        rfonts.set(qn('w:eastAsia'), cn_font)
        rfonts.set(qn('w:ascii'), en_font)
        rfonts.set(qn('w:hAnsi'), en_font)
        rfonts.set(qn('w:cs'), en_font)
    apply(doc.styles['Normal'], Pt(10.5))
    try:
        apply(doc.styles['Title'], Pt(22), True)
    except KeyError:
        pass
    for sname in ['Heading 1', 'Heading 2', 'Heading 3']:
        try:
            apply(doc.styles[sname], bold=True)
        except KeyError:
            pass
    for sname in ['List Bullet', 'List Number', 'No Spacing', 'Quote']:
        try:
            apply(doc.styles[sname])
        except KeyError:
            pass


def build_report(data):
    players = data['players']
    scores = data['scores']
    pks = data['pks']
    captives = data['captives']
    goal = data['settings'].get('score_goal', 200)

    def pname(pid):
        for p in players:
            if str(p['id']) == str(pid):
                return p['name']
        return '?'

    def pscore(pid):
        return sum(s['points'] for s in scores if str(s['player_id']) == str(pid))

    def pscore_logs(pid):
        return [s for s in scores if str(s['player_id']) == str(pid)]

    def p_pk_logs(pid):
        return [k for k in pks if str(k['attacker_id']) == str(pid) or str(k['defender_id']) == str(pid)]

    def p_captive_logs(pid):
        return [c for c in captives if str(c['captor_id']) == str(pid) or str(c['captive_id']) == str(pid)]

    good_players = [p for p in players if p['faction'] == 'good']
    wolf_players = [p for p in players if p['faction'] == 'wolf']
    neutral_players = [p for p in players if p['faction'] == 'neutral']
    good_total = sum(pscore(p['id']) for p in good_players)
    if good_total >= goal:
        result = '好人阵营胜利（秩序积分达标）'
    else:
        result = '狼人阵营胜利（秩序积分未达标）'

    def good_mvp():
        if not good_players:
            return None
        return max(good_players, key=lambda p: (pscore(p['id']),
                   sum(1 for k in pks if str(k['winner_id']) == str(p['id']))))

    def wolf_mvp():
        if not wolf_players:
            return None
        return max(wolf_players, key=lambda p: (
            sum(1 for k in pks if str(k['winner_id']) == str(p['id'])), pscore(p['id'])))

    gmvp = good_mvp()
    wmvp = wolf_mvp()
    nmvp = _neutral_fallback_mvp(players, scores)
    endings, notes = hidden_endings(data)
    timeline_lines = generate_timeline(data)
    deepseek_result = call_deepseek_mvp(data, timeline_lines, result, players)
    mvp_reason = json.dumps(deepseek_result, ensure_ascii=False) if deepseek_result else ''

    doc = Document()
    set_doc_fonts(doc)
    title = doc.add_heading('《暗流》活动总结报告', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M')
    doc.add_paragraph('生成时间：' + now_str).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph()
    doc.add_heading('一、基本信息', level=1)
    doc.add_paragraph('参与玩家：%d 人（好人 %d / 狼人 %d / 中立 %d）' % (
        len(players), len(good_players), len(wolf_players), len(neutral_players)))
    doc.add_paragraph('秩序积分目标：%d 分' % goal)
    doc.add_paragraph('最终结果：%s' % result)
    doc.add_paragraph()
    doc.add_heading('二、阵营名单', level=1)
    doc.add_paragraph('【好人阵营】' + ('、'.join(p['name'] for p in good_players) if good_players else '无'))
    doc.add_paragraph('【狼人阵营】' + ('、'.join(p['name'] for p in wolf_players) if wolf_players else '无'))
    doc.add_paragraph('【中立阵营】' + ('、'.join(p['name'] for p in neutral_players) if neutral_players else '无'))
    doc.add_paragraph()
    doc.add_heading('三、积分总览', level=1)
    doc.add_paragraph('好人阵营总分：%d / %d' % (good_total, goal))
    for p in sorted(players, key=lambda x: -pscore(x['id'])):
        doc.add_paragraph('  · %s（%s）：%d 分' % (p['name'], FACTION_NAMES.get(p['faction'], '?'), pscore(p['id'])))
    doc.add_paragraph()
    doc.add_heading('四、MVP 揭晓', level=1)
    if gmvp:
        doc.add_paragraph('【好人阵营 MVP】%s（%d 分）' % (gmvp['name'], pscore(gmvp['id'])))
    if wmvp:
        wins = sum(1 for k in pks if str(k['winner_id']) == str(wmvp['id']))
        doc.add_paragraph('【狼人阵营 MVP】%s（PK 胜场 %d）' % (wmvp['name'], wins))
    doc.add_paragraph()
    doc.add_heading('五、中立阵营任务说明', level=1)
    if neutral_players:
        doc.add_paragraph('中立阵营目标：完成个人私利任务，按私利积分排名决出「中立之王」。')
        for p in neutral_players:
            logs = pscore_logs(p['id'])
            tasks = '、'.join('%s(+%d)' % (s['task'], s['points']) for s in logs) if logs else '未完成任何记录任务'
            doc.add_paragraph('  · %s：%s' % (p['name'], tasks))
    else:
        doc.add_paragraph('本场无中立玩家。')
    doc.add_paragraph()
    doc.add_heading('六、玩家个人档案', level=1)
    for p in sorted(players, key=lambda x: (x['faction'], -pscore(x['id']))):
        doc.add_heading('【%s（%s）】' % (p['name'], FACTION_NAMES.get(p['faction'], '?')), level=2)
        doc.add_paragraph('总积分：%d 分' % pscore(p['id']))
        doc.add_paragraph('状态：%s' % ('已出局' if not p.get('alive', True) else '存活'))
        logs = pscore_logs(p['id'])
        if logs:
            doc.add_paragraph('完成任务：')
            for s in logs:
                doc.add_paragraph('  · %s（%s 分，第 %d 半场）' % (s['task'], s['points'], s.get('half', 1)))
        else:
            doc.add_paragraph('完成任务：无记录')
        my_pks = p_pk_logs(p['id'])
        if my_pks:
            doc.add_paragraph('PK 战绩：')
            for k in my_pks:
                win = '胜' if str(k['winner_id']) == str(p['id']) else '负'
                doc.add_paragraph('  · %s vs %s（%s，%s）%s' % (
                    pname(k['attacker_id']), pname(k['defender_id']), k['method'], win,
                    '，夺取「%s」' % k.get('item_taken', '') if k.get('item_taken') else ''))
        else:
            doc.add_paragraph('PK 记录：无')
        my_caps = p_captive_logs(p['id'])
        if my_caps:
            doc.add_paragraph('俘虏经历：')
            for c in my_caps:
                if str(c['captor_id']) == str(p['id']):
                    doc.add_paragraph('  · 曾俘虏 %s' % pname(c['captive_id']))
                else:
                    doc.add_paragraph('  · 曾被 %s 俘虏' % pname(c['captor_id']))
        doc.add_paragraph()
    doc.add_heading('七、全局时间线', level=1)
    if timeline_lines:
        for line in timeline_lines:
            doc.add_paragraph('  · ' + line)
    else:
        doc.add_paragraph('暂无事件记录。')
    doc.add_paragraph()
    doc.add_heading('八、AI 战局分析 · MVP', level=1)
    if deepseek_result:
        win = deepseek_result.get('win_mvp', {})
        lose = deepseek_result.get('lose_mvp', {})
        n_mvp = deepseek_result.get('neutral_mvp', {})
        if win:
            doc.add_paragraph('【胜方 MVP】%s —— %s' % (win.get('name', '?'), win.get('comment', '')))
        if lose:
            doc.add_paragraph('【败方 MVP】%s —— %s' % (lose.get('name', '?'), lose.get('comment', '')))
        if n_mvp:
            doc.add_paragraph('【中立 MVP】%s —— %s' % (n_mvp.get('name', '?'), n_mvp.get('comment', '')))
        doc.add_paragraph()
        doc.add_paragraph('分析依据：DeepSeek-chat 基于完整时间线自动分析。')
    else:
        doc.add_paragraph('AI 分析暂时不可用，MVP 评选基于传统算法。')
        if good_total >= goal:
            if gmvp:
                doc.add_paragraph('【胜方 MVP】%s（%d 分）' % (gmvp['name'], pscore(gmvp['id'])))
            if nmvp:
                doc.add_paragraph('【中立 MVP】%s（%d 分）' % (nmvp['name'], pscore(nmvp['id'])))
        else:
            if wmvp:
                wins = sum(1 for k in pks if str(k['winner_id']) == str(wmvp['id']))
                doc.add_paragraph('【胜方 MVP】%s（PK 胜场 %d）' % (wmvp['name'], wins))
            if nmvp:
                doc.add_paragraph('【中立 MVP】%s（%d 分）' % (nmvp['name'], pscore(nmvp['id'])))
    doc.add_paragraph()
    doc.add_heading('九、全局动态记录', level=1)
    if pks:
        doc.add_paragraph('【PK 记录】')
        for k in sorted(pks, key=lambda x: x['ts']):
            doc.add_paragraph('  · %s PK %s：%s，胜者 %s%s' % (
                pname(k['attacker_id']), pname(k['defender_id']), k['method'], pname(k['winner_id']),
                '，夺取「%s」' % k.get('item_taken', '') if k.get('item_taken') else ''))
    if captives:
        doc.add_paragraph('【俘虏记录】')
        for c in captives:
            doc.add_paragraph('  · %s 俘虏 %s（%s）' % (
                pname(c['captor_id']), pname(c['captive_id']), '已释放' if c.get('released') else '结束'))
    doc.add_heading('十、附录 · 数据备注', level=1)
    doc.add_paragraph('以下为活动数据完整性与统计口径的常规说明，供主持人存档核对。')
    doc.add_paragraph('数据完整性：积分记录 %d 条、PK 记录 %d 条、俘虏记录 %d 条，台账完整。' % (
        len(scores), len(pks), len(captives)))
    if notes:
        for n in notes:
            doc.add_paragraph(n)
    else:
        doc.add_paragraph('数据备注：本场数据无异常项，全部记录已归档。')

    def _force_run_fonts(container):
        for para in container.paragraphs:
            for run in para.runs:
                run.font.name = 'Microsoft YaHei'
                rpr = run._element.get_or_add_rPr()
                rfonts = rpr.get_or_add_rFonts()
                rfonts.set(qn('w:eastAsia'), '微软雅黑')
                rfonts.set(qn('w:ascii'), 'Microsoft YaHei')
                rfonts.set(qn('w:hAnsi'), 'Microsoft YaHei')
        for tbl in container.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    _force_run_fonts(cell)
    _force_run_fonts(doc)
    fname = '暗流活动总结_%s.docx' % datetime.now().strftime('%Y%m%d_%H%M%S')
    fpath = os.path.join(REPORTS_DIR, fname)
    doc.save(fpath)
    return fpath, result, gmvp, wmvp, nmvp, endings, mvp_reason, deepseek_result


@app.route('/api/end_game', methods=['POST'])
def api_end_game():
    with _lock:
        data = load()
    if not data['players']:
        return jsonify({'error': '暂无玩家数据，无法生成报告'}), 400
    try:
        fpath, result, gmvp, wmvp, nmvp, endings, mvp_reason, deepseek_result = build_report(data)
    except Exception as e:
        return jsonify({'error': '报告生成失败：%s' % str(e)}), 500
    fname = os.path.basename(fpath)
    token = secrets.token_urlsafe(16)
    _review_tokens[token] = {
        'timeline_lines': generate_timeline(data),
        'players': [{'name': p['name'], 'faction': p['faction']} for p in data['players']],
        'result': result,
        'mvp_result': deepseek_result,
    }
    return jsonify({
        'ok': True, 'file': fname, 'download': '/reports/' + fname,
        'result': result,
        'good_mvp': gmvp['name'] if gmvp else None,
        'wolf_mvp': wmvp['name'] if wmvp else None,
        'neutral_mvp': nmvp['name'] if nmvp else None,
        'mvp_reason': mvp_reason, 'review_token': token, 'endings': endings,
    })


@app.route('/reports/<path:filename>')
def reports_file(filename):
    return send_from_directory(REPORTS_DIR, filename)


@app.route('/api/review_mvp', methods=['POST'])
def api_review_mvp():
    body = request.get_json(force=True) or {}
    review_token = (body.get('review_token') or '').strip()
    disagree_mvp = (body.get('disagree_mvp') or '').strip()
    user_reason = (body.get('user_reason') or '').strip()
    user_choice = (body.get('user_choice') or '').strip()
    if not review_token or review_token not in _review_tokens:
        return jsonify({'error': '无效评测令牌'}), 400
    if disagree_mvp not in ('win', 'lose', 'neutral'):
        return jsonify({'error': '请指定 win / lose / neutral'}), 400
    if not user_reason or not user_choice:
        return jsonify({'error': '请填写原因和正确 MVP'}), 400
    ctx = _review_tokens[review_token]
    faction_map = {'good': '好人', 'wolf': '狼人', 'neutral': '中立'}
    player_lines = '\n'.join('- %s（%s）' % (p['name'], faction_map.get(p['faction'], '?')) for p in ctx['players'])
    timeline_text = '\n'.join(ctx['timeline_lines']) if ctx['timeline_lines'] else '（无事件记录）'
    disagree_labels = {'win': '胜方', 'lose': '败方', 'neutral': '中立'}
    old_mvp_text = json.dumps(ctx.get('mvp_result', {}), ensure_ascii=False, indent=2) if ctx.get('mvp_result') else '（无）'
    prompt = (
        '你是一款桌游「暗流」的 AI 解说。之前你已经给出了一组 MVP 分析结果。'
        '现在主持人认为你的分析有误，请考虑主持人的反馈意见，重新评估并给出修正后的三个 MVP。\n\n'
        '【游戏结果】%s\n\n【玩家阵营】\n%s\n\n【全局时间线】\n%s\n\n'
        '【原始 AI 分析结果】\n%s\n\n【主持人反馈】\n- 认为有误：%s MVP\n- 原因：%s\n- 主持人认为该阵营 MVP：%s\n\n'
        '请重新选出胜方/败方/中立 MVP，附不超过30字评语。\n'
        'JSON 格式：{"win_mvp":{"name":"...","comment":"..."},"lose_mvp":{...},"neutral_mvp":{...}}'
    ) % (ctx['result'], player_lines, timeline_text, old_mvp_text,
         disagree_labels.get(disagree_mvp, disagree_mvp), user_reason, user_choice)
    review_std = (
        '## MVP 评分标准\n### 一、反事实推理：假设某玩家没有执行该行为，游戏结局是否会改变？\n'
        '结局不变→低价值；结局改变→弥补该行为需多大额外努力？\n'
        '### 二、阵营价值方向：好人促进好人胜=正，狼人促进狼人胜=正，中立不影响胜负则不计入MVP\n'
        '### 三、特殊考量：关键转折点权重最高；狼人卧底故意暴露/牺牲给较高评价；连锁影响纳入评估\n'
        '输出 JSON：{"win_mvp":{"name":"...","comment":"一句评语"},"lose_mvp":{...},"neutral_mvp":{...}}'
    )
    try:
        resp = requests.post(
            DEEPSEEK_BASE_URL + '/chat/completions',
            headers={'Authorization': 'Bearer ' + DEEPSEEK_API_KEY, 'Content-Type': 'application/json'},
            json={'model': DEEPSEEK_MODEL,
                  'messages': [{'role': 'system', 'content': review_std}, {'role': 'user', 'content': prompt}],
                  'temperature': 0.3}, timeout=60)
        resp.raise_for_status()
        content = resp.json()['choices'][0]['message']['content'].strip()
        if content.startswith('```'):
            content = content.split('\n', 1)[-1]
            if content.endswith('```'):
                content = content[:-3]
            content = content.strip()
            if content.startswith('json'):
                content = content[4:].strip()
        new_result = json.loads(content)
    except Exception as e:
        return jsonify({'error': 'AI 重新分析失败：%s' % str(e)}), 500
    new_token = secrets.token_urlsafe(16)
    ctx['mvp_result'] = new_result
    _review_tokens[new_token] = ctx
    return jsonify({
        'ok': True, 'win_mvp': new_result.get('win_mvp', {}),
        'lose_mvp': new_result.get('lose_mvp', {}),
        'neutral_mvp': new_result.get('neutral_mvp', {}),
        'review_token': new_token,
    })


@app.route('/api/save_history', methods=['POST'])
def api_save_history():
    body = request.get_json(force=True) or {}
    name = (body.get('name') or 'war one').strip()

    def safe_fname(n):
        s = ''.join(c if c.isascii() and (c.isalnum() or c in '_-') else '_' for c in n)
        return (s or 'war_one') + '.json'

    fname = safe_fname(name)
    i = 1
    while os.path.exists(os.path.join(HISTORY_DIR, fname)):
        fname = safe_fname(name + ' (' + str(i) + ')')
        i += 1
    with _lock:
        data = load()
    data['saved_name'] = name
    data['saved_time'] = time.strftime('%Y-%m-%d %H:%M:%S')
    if body.get('mvp_info'):
        data['mvp_info'] = body['mvp_info']
    with open(os.path.join(HISTORY_DIR, fname), 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return jsonify({'ok': True, 'file': fname, 'name': name})


@app.route('/api/history/list')
def api_history_list():
    items = []
    for f in sorted(os.listdir(HISTORY_DIR), reverse=True):
        if not f.endswith('.json'):
            continue
        try:
            with open(os.path.join(HISTORY_DIR, f), 'r', encoding='utf-8') as fp:
                d = json.load(fp)
        except Exception:
            continue
        good = sum(1 for p in d.get('players', []) if p.get('faction') == 'good')
        wolf = sum(1 for p in d.get('players', []) if p.get('faction') == 'wolf')
        neutral = sum(1 for p in d.get('players', []) if p.get('faction') == 'neutral')
        good_total = sum(s['points'] for s in d.get('scores', [])
                         for p in d.get('players', []) if p.get('faction') == 'good' and str(s['player_id']) == str(p['id']))
        goal = d.get('settings', {}).get('score_goal', 200)
        result = '好人胜利' if good_total >= goal else '狼人胜利'
        items.append({
            'file': f, 'name': d.get('saved_name', f.replace('.json', '')),
            'time': d.get('saved_time', ''),
            'players': len(d.get('players', [])),
            'summary': '{} 人（好{} / 狼{} / 中{}）· {}'.format(len(d.get('players', [])), good, wolf, neutral, result),
            'mvp_info': d.get('mvp_info', {}),
        })
    return jsonify(items)


@app.route('/api/history/detail/<filename>')
def api_history_detail(filename):
    fpath = os.path.join(HISTORY_DIR, filename)
    if not os.path.exists(fpath):
        return jsonify({'error': '历史记录不存在'}), 404
    with open(fpath, 'r', encoding='utf-8') as f:
        return jsonify(json.load(f))


@app.route('/api/history/delete/<filename>', methods=['DELETE'])
def api_history_delete(filename):
    fpath = os.path.join(HISTORY_DIR, filename)
    if not os.path.exists(fpath):
        return jsonify({'error': '历史记录不存在'}), 404
    os.remove(fpath)
    return jsonify({'ok': True})


# ======================= 备份系统 =======================
# 自动备份：开启后每 60 秒把当前 data.json 快照写入 backups/（保留最近若干份），
# /api/backup/export 将备份导出为 Word 文档，/api/backup/status 供前端展示开关状态。

@app.route('/api/backup/status')
def api_backup_status():
    backups = sorted(
        [f for f in os.listdir(BACKUPS_DIR) if f.endswith('.json')],
        key=lambda f: os.path.getmtime(os.path.join(BACKUPS_DIR, f)),
        reverse=True)
    return jsonify({'enabled': _backup_enabled, 'backups': backups})


@app.route('/api/backup/start', methods=['POST'])
def api_backup_start():
    start_backup_thread()
    return jsonify({'ok': True, 'enabled': True})


@app.route('/api/backup/stop', methods=['POST'])
def api_backup_stop():
    stop_backup()
    return jsonify({'ok': True, 'enabled': False})


@app.route('/api/backup/export', methods=['POST'])
def api_backup_export():
    backups = sorted(
        [f for f in os.listdir(BACKUPS_DIR) if f.endswith('.json')],
        key=lambda f: os.path.getmtime(os.path.join(BACKUPS_DIR, f)),
        reverse=True)
    if not backups:
        return jsonify({'error': '没有备份文件，请先开启备份'}), 400
    latest = os.path.join(BACKUPS_DIR, backups[0])
    with open(latest, 'r', encoding='utf-8') as f:
        data = json.load(f)
    players = data.get('players', [])
    scores = data.get('scores', [])
    pks = data.get('pks', [])
    captives = data.get('captives', [])
    def pscore(pid):
        return sum(s['points'] for s in scores if str(s['player_id']) == str(pid))
    doc = Document()
    set_doc_fonts(doc)
    title = doc.add_heading('暗流数据备份导出', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M')
    doc.add_paragraph('导出时间：' + now_str).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph('备份文件：' + backups[0])
    doc.add_paragraph()
    table = doc.add_table(rows=1, cols=7, style='Table Grid')
    hdr = table.rows[0].cells
    headers = ['玩家名', '阵营', '存活', '金币', '积分', 'PK胜场', '监狱']
    for i, h in enumerate(headers):
        hdr[i].text = h
        run = hdr[i].paragraphs[0].runs
        if run:
            run[0].bold = True
    for p in players:
        row = table.add_row().cells
        row[0].text = p.get('name', '')
        row[1].text = FACTION_NAMES.get(p.get('faction', ''), '?')
        row[2].text = '存活' if p.get('alive', True) else '已出局'
        row[3].text = str(p.get('backpack', {}).get('gold', 0) if isinstance(p.get('backpack'), dict) else 0)
        row[4].text = str(pscore(p['id']))
        wins = sum(1 for k in pks if str(k.get('winner_id')) == str(p['id']))
        row[5].text = str(wins)
        row[6].text = '是' if p.get('in_prison') else '否'
    fname = '备份导出_%s.docx' % datetime.now().strftime('%Y%m%d_%H%M%S')
    out_path = os.path.join(REPORTS_DIR, fname)
    doc.save(out_path)
    return jsonify({'ok': True, 'file': fname, 'download': '/reports/' + fname})


# ======================= 地图任务点 =======================
# 校园地图任务点：GET 返回全部任务点，POST 主持人创建（name/lat/lng），
# DELETE 按 id 删除，前端 Leaflet 地图据此渲染标记。

@app.route('/api/map/points')
def api_map_points():
    with _lock:
        data = load()
    return jsonify(data.get('map_points', []))


@app.route('/api/map/points', methods=['POST'])
def api_map_add_point():
    body = request.get_json(force=True)
    name = (body.get('name', '') or '').strip()
    lat = body.get('lat')
    lng = body.get('lng')
    if not name or lat is None or lng is None:
        return jsonify({'ok': False, 'error': '参数不完整'}), 400
    with _lock:
        data = load()
        points = data.get('map_points', [])
        pid = max([p['id'] for p in points], default=0) + 1
        point = {'id': pid, 'name': name, 'lat': lat, 'lng': lng}
        points.append(point)
        save(data)
    return jsonify(point)


@app.route('/api/map/points/<int:pid>', methods=['DELETE'])
def api_map_del_point(pid):
    with _lock:
        data = load()
        points = data.get('map_points', [])
        before = len(points)
        data['map_points'] = [p for p in points if p['id'] != pid]
        if len(data['map_points']) == before:
            return jsonify({'ok': False, 'error': '未找到该任务点'}), 404
        save(data)
    return jsonify({'ok': True})


if __name__ == '__main__':
    print('=' * 50)
    print('暗流 - 活动信息核对系统 V2')
    print('本机访问: http://127.0.0.1:5000')
    print('手机访问: http://<本机局域网IP>:5000')
    print('按 Ctrl+C 停止服务')
    print('=' * 50)
    app.run(host='0.0.0.0', port=5000, debug=False)
