#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""路线B｜高潜力实时检测器 —— 本地 Python 后端服务

职责：
  1) 真正调用 高潜力初筛分类器/classifier.py 的模型（joblib）做预测；
  2) 实时调 抖音同城公开 feed（与采集脚本同一接口）作为「当下同城参照」；
  3) 把每一步的耗时与中间量如实返回给前端页面显示（不做任何假延时）。

启动：python3 app.py    →  http://127.0.0.1:8765
"""
from __future__ import annotations

import json
import sys
import threading
import time
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs

import numpy as np
import pandas as pd
import requests

BASE = Path(__file__).resolve().parent
# 兼容两种目录布局：
#   ① 仓库里：分类器与 xlsx 就在上一级（BASE.parent）
#   ② 本地「实践作业/」里：它们在 ../路线B_最终提交包/ 下
if (BASE.parent / '高潜力初筛分类器').is_dir():
    PKG = BASE.parent
elif (BASE.parent / '路线B_最终提交包' / '高潜力初筛分类器').is_dir():
    PKG = BASE.parent / '路线B_最终提交包'
else:
    PKG = BASE.parent
CLS_DIR = PKG / '高潜力初筛分类器'
sys.path.insert(0, str(CLS_DIR))
import classifier as C  # noqa: E402

# ---------------- 模型常驻内存 ----------------
T_BOOT = time.perf_counter()
BUNDLES = {
    'all': C.joblib.load(CLS_DIR / '模型_all300.joblib'),
    'train180': C.joblib.load(CLS_DIR / '模型_train180.joblib'),
}
def load_300_fast() -> pd.DataFrame:
    """与 classifier.load_data() 同口径，但整表读一次（openpyxl 逐格读要 40s）。"""
    xls = PKG / '路线B_同城真实生活UGC_补样后300条有效版.xlsx'
    raw = pd.read_excel(xls, sheet_name='正式样本', engine='openpyxl')
    raw = raw[raw['人工复核结果'].astype(str).str.strip() == '保留'].copy()
    df = pd.DataFrame({
        'sample_id': raw['样本编号'].astype(str),
        'aweme_id': raw['视频ID'].astype(str),
        'topic': raw['人工题材子类'].where(raw['人工题材子类'].notna(), raw['题材子类']),
        'published_at': pd.to_datetime(raw['发布时间']),
        'digg_count': raw['点赞'].astype(int),
        'comment_count': raw['评论'].astype(int),
        'share_count': raw['转发'].astype(int),
        'collect_count': raw['收藏'].astype(int),
    })
    assert len(df) == 300, len(df)
    df = df.sort_values(['published_at', 'aweme_id'], ascending=True).reset_index(drop=True)
    df['split'] = ['train'] * 180 + ['validation'] * 60 + ['test_locked'] * 60
    return df


DATA300 = load_300_fast()
REF_TRAIN = DATA300[DATA300['split'] == 'train'].copy()
BOOT_MS = (time.perf_counter() - T_BOOT) * 1000
TOPICS = sorted(DATA300['topic'].dropna().unique().tolist())

# ---------------- 实时同城 feed ----------------
PLACES = {
    '北京': ('100000', 116.3109, 39.9925), '上海': ('310000', 121.503, 31.297),
    '杭州': ('330000', 120.127, 30.263), '武汉': ('420000', 114.355, 30.536),
    '广州': ('440000', 113.298, 23.096), '深圳': ('440000', 113.936, 22.532),
    '成都': ('510000', 104.063, 30.631), '重庆': ('500000', 106.466, 29.564),
    '西安': ('610000', 108.983, 34.246), '南京': ('320000', 118.778, 32.054),
}
FEED_URL = 'https://api.amemv.com/aweme/v1/nearby/feed/'
_FEED_CACHE: dict = {'at': 0.0, 'key': '', 'payload': None}
_FEED_LOCK = threading.Lock()


def fetch_city(city: str, count: int = 20, timeout: float = 8.0) -> dict:
    code, lng, lat = PLACES[city]
    params = {
        'max_cursor': 0, 'min_cursor': 0, 'count': count, 'feed_style': 1,
        'filter_warn': 0, 'poi_class_code': 0, 'city': code,
        'longitude': lng, 'latitude': lat, 'location_permission': 1,
    }
    t0 = time.perf_counter()
    r = requests.get(FEED_URL, params=params, headers={'User-Agent': 'okhttp/3.10.0.1'}, timeout=timeout)
    ms = (time.perf_counter() - t0) * 1000
    j = r.json()
    items = j.get('aweme_list') or []
    out = []
    for it in items:
        st = it.get('statistics') or {}
        desc = (it.get('desc') or '').strip()
        out.append({
            'aweme_id': str(it.get('aweme_id') or ''),
            'desc': desc[:78],
            'digg_count': int(st.get('digg_count') or 0),
            'comment_count': int(st.get('comment_count') or 0),
            'share_count': int(st.get('share_count') or 0),
            'collect_count': int(st.get('collect_count') or 0),
        })
    return {'city': city, 'http': r.status_code, 'ms': round(ms, 1), 'items': out}


def live_feed(cities: list[str], with_labels: bool = True) -> dict:
    """实时拉若干城市同城公开 feed → 用训练集 180 条参照算同一套 S（仅作参照）。"""
    key = ','.join(cities)
    now = time.time()
    with _FEED_LOCK:
        if _FEED_CACHE['key'] == key and now - _FEED_CACHE['at'] < 45 and _FEED_CACHE['payload']:
            return dict(_FEED_CACHE['payload'], cached=True)

    t0 = time.perf_counter()
    results, errors = [], []
    with ThreadPoolExecutor(max_workers=min(4, len(cities))) as ex:
        futs = {ex.submit(fetch_city, c): c for c in cities}
        for f, c in futs.items():
            try:
                results.append(f.result())
            except Exception as e:  # noqa: BLE001
                errors.append({'city': c, 'error': f'{type(e).__name__}: {str(e)[:80]}'})
    total_ms = (time.perf_counter() - t0) * 1000

    rows = []
    for res in results:
        for it in res['items']:
            rows.append(dict(it, city=res['city']))
    payload = {
        'ok': bool(rows) and not errors,
        'cities': [r['city'] for r in results],
        'city_ms': [{'city': r['city'], 'ms': r['ms'], 'n': len(r['items'])} for r in results],
        'errors': errors,
        'elapsed_ms': round(total_ms, 1),
        'n_items': len(rows),
    }
    if rows and with_labels:
        df = pd.DataFrame(rows)
        lab = C.add_labels(df, REF_TRAIN)
        df['score_S'] = lab['score_S']
        df['high_potential'] = lab['high_potential']
        payload['high_potential_n'] = int(df['high_potential'].sum())
        payload['high_potential_rate'] = round(float(df['high_potential'].mean()), 3)
        payload['median'] = {
            'digg': int(df['digg_count'].median()), 'comment': int(df['comment_count'].median()),
            'share': int(df['share_count'].median()), 'collect': int(df['collect_count'].median()),
        }
        top = df.sort_values('digg_count', ascending=False).head(5)
        payload['top'] = [
            {'city': r.city, 'desc': r.desc, 'digg': int(r.digg_count), 'comment': int(r.comment_count),
             'share': int(r.share_count), 'S': round(float(r.score_S), 3), 'hp': int(r.high_potential)}
            for r in top.itertuples()
        ]
        payload['items'] = [
            {'city': r.city, 'desc': r.desc, 'digg_count': int(r.digg_count),
             'comment_count': int(r.comment_count), 'share_count': int(r.share_count),
             'score_S': float(r.score_S), 'high_potential': int(r.high_potential)}
            for r in df.itertuples()
        ]
    with _FEED_LOCK:
        _FEED_CACHE.update({'at': now, 'key': key, 'payload': payload})
    out = dict(payload)
    out['cached'] = False
    return out


def similar_live(text: str, items: list[dict], k: int = 5) -> list[dict]:
    """把输入文案与实时同城文案放一起做字符 2–4gram TF-IDF，余弦相似度取前 k 条。"""
    from sklearn.feature_extraction.text import TfidfVectorizer
    docs = [text] + [(it.get('desc') or '') for it in items]
    vec = TfidfVectorizer(analyzer='char', ngram_range=(2, 4), min_df=1, sublinear_tf=True)
    X = vec.fit_transform(docs)
    sims = (X[0] @ X[1:].T).toarray()[0]
    order = np.argsort(-sims)[:k]
    res = []
    for i in order:
        it = items[int(i)]
        res.append({
            'city': it['city'], 'desc': it['desc'], 'digg': int(it['digg_count']),
            'comment': int(it['comment_count']), 'share': int(it['share_count']),
            'S': round(float(it['score_S']), 3), 'hp': int(it['high_potential']),
            'sim': round(float(sims[int(i)]), 3),
        })
    return res


# ---------------- 预测 ----------------
def predict(payload: dict) -> dict:
    text = (payload.get('text') or '').strip()
    duration = payload.get('duration')
    hour = payload.get('hour')
    which = payload.get('which') or 'all'
    weekday = payload.get('weekday')
    topic = payload.get('topic') or None
    trace: list[dict] = []

    def step(msg: str, ms: float | None = None, tag: str = 'info'):
        trace.append({'msg': msg, 'ms': None if ms is None else round(ms, 2), 'tag': tag})

    if not text:
        return {'ok': False, 'error': '文案不能为空'}
    if duration in (None, ''):
        return {'ok': False, 'error': '请填写时长（秒）'}
    if hour in (None, ''):
        return {'ok': False, 'error': '请填写发布小时（0–23）'}
    try:
        duration = float(duration)
        hour = int(hour)
        weekday = None if weekday in (None, '', 'none') else int(weekday)
    except (TypeError, ValueError):
        return {'ok': False, 'error': '时长/小时/星期格式不对'}
    if which not in BUNDLES:
        which = 'all'

    bundle = BUNDLES[which]
    step(f'Python 后端收到请求（模型 {("全量300版" if which == "all" else "审计180版")} 已常驻内存，boot {BOOT_MS:.0f} ms）', 0.0, 'boot')

    # 第一步（若有勾选城市）：先实时拉同城 feed，并在里面找相似文案
    feed, sims = None, []
    if payload.get('feed', True):
        cities = payload.get('cities') or ['杭州', '上海', '成都']
        cities = [c for c in cities if c in PLACES][:4] or ['杭州', '上海', '成都']
        t0 = time.perf_counter()
        feed = live_feed(cities)
        feed_ms = (time.perf_counter() - t0) * 1000
        if feed['ok']:
            step('实时同城公开 feed：' + '、'.join(feed['cities']) + f' 拉到 {feed["n_items"]} 条'
                 + ('（45s 内缓存）' if feed.get('cached') else ''), feed_ms, 'feed')
        else:
            step('实时同城 feed 拉取失败（' + (feed.get('errors') or [{}])[0].get('error', '网络异常') + '）', feed_ms, 'warn')

    if feed and feed.get('ok') and feed.get('items'):
        t0 = time.perf_counter()
        sims = similar_live(text, feed['items'], k=5)
        sim_ms = (time.perf_counter() - t0) * 1000
        top_sim = sims[0]['sim'] if sims else 0.0
        n_hp = sum(1 for s in sims if s.get('hp'))
        step(f'在同城实时文案里找相似：字符 2–4gram TF-IDF 余弦，Top {len(sims)}（最高相似度 {top_sim:.2f}，'
             f'其中高潜力参照 {n_hp} 条）', sim_ms, 'sim')

    # 第二步：模型打分（模型不变，仍用 300 条训练版 / 180 审计版）
    one = {'text': text, 'duration': duration, 'publish_hour': hour}
    if weekday is not None:
        one['publish_weekday'] = str(weekday)
    if topic:
        one['topic'] = topic
    df1 = pd.DataFrame([one])

    # 特征化 → 打分
    t0 = time.perf_counter()
    frame = C._frame(df1)
    x_txt = bundle['vectorizer'].transform(frame['text'])
    txt_ms = (time.perf_counter() - t0) * 1000
    hits = int(x_txt.nnz)
    vocab = len(bundle['vectorizer'].vocabulary_)
    step(f'TF-IDF 字符 2–4gram 特征化：命中 {hits} 个词条（词表 {vocab}）', txt_ms, 'txt')

    t0 = time.perf_counter()
    x_ctx = bundle['context'].transform(frame)
    ctx_ms = (time.perf_counter() - t0) * 1000
    step('上下文特征：log1p(时长)、发布小时、星期 one-hot、题材 one-hot', ctx_ms, 'ctx')

    t0 = time.perf_counter()
    res = C.predict_frame(bundle, df1).iloc[0]
    pred_ms = (time.perf_counter() - t0) * 1000
    score = float(res['score'])
    label = int(res['label'])
    step(f'LogisticRegression 打分 → σ = {score:.3f}，阈值 {bundle["threshold"]} → {"高潜力候选" if label else "不优先"}', pred_ms, 'model')

    t0 = time.perf_counter()
    explain_txt = C.explain(bundle, one, k=6)
    exp_ms = (time.perf_counter() - t0) * 1000
    step('归因拆解：截距 + 文本块 + 上下文块 → 加分项 / 减分项', exp_ms, 'explain')

    # 另一版对照分（只读对比，不做判定）
    other_key = 'train180' if which == 'all' else 'all'
    other_score = float(C.predict_frame(BUNDLES[other_key], df1).iloc[0]['score'])

    out = {
        'ok': True,
        'model': which,
        'model_name': '全量 300 版（默认交付）' if which == 'all' else '审计 180 版（报告口径）',
        'score': round(score, 4),
        'threshold': bundle['threshold'],
        'label': label,
        'other_score': round(other_score, 4),
        'other_model': other_key,
        'explain': explain_txt,
        'hits': hits,
        'vocab': vocab,
        'trace': trace,
    }

    if feed is not None:
        out['feed'] = dict(feed, similar=sims)
    return out


# ---------------- HTTP ----------------
class Handler(BaseHTTPRequestHandler):
    server_version = 'RouteB-Realtime/1.0'

    def log_message(self, fmt, *args):  # 安静一点
        return

    def _send(self, code: int, body: bytes, ctype: str):
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode('utf-8'), 'application/json; charset=utf-8')

    def do_GET(self):
        u = urlparse(self.path)
        if u.path in ('/', '/index.html'):
            html = (BASE / 'index.html').read_bytes()
            self._send(200, html, 'text/html; charset=utf-8')
            return
        if u.path == '/api/meta':
            self._json({
                'ok': True, 'boot_ms': round(BOOT_MS, 1),
                'models': {
                    'all': {'name': '全量 300 版（默认交付）', 'n': BUNDLES['all']['n_fit'], 'pos': BUNDLES['all']['pos_fit'],
                            'vocab': len(BUNDLES['all']['vectorizer'].vocabulary_), 'threshold': BUNDLES['all']['threshold']},
                    'train180': {'name': '审计 180 版（报告口径）', 'n': BUNDLES['train180']['n_fit'], 'pos': BUNDLES['train180']['pos_fit'],
                                 'vocab': len(BUNDLES['train180']['vectorizer'].vocabulary_), 'threshold': BUNDLES['train180']['threshold']},
                },
                'topics': TOPICS, 'cities': list(PLACES.keys()),
            })
            return
        if u.path == '/api/feed':
            qs = parse_qs(u.query)
            cs = (qs.get('cities') or ['杭州,上海,成都'])[0].split(',')
            cs = [c for c in cs if c in PLACES] or ['杭州', '上海', '成都']
            self._json({'ok': True, 'feed': live_feed(cs)})
            return
        self._send(404, b'not found', 'text/plain; charset=utf-8')

    def do_POST(self):
        u = urlparse(self.path)
        if u.path != '/api/predict':
            self._send(404, b'not found', 'text/plain; charset=utf-8')
            return
        try:
            n = int(self.headers.get('Content-Length') or 0)
            payload = json.loads(self.rfile.read(n).decode('utf-8')) if n else {}
        except Exception:  # noqa: BLE001
            self._json({'ok': False, 'error': '请求 JSON 解析失败'}, 400)
            return
        t0 = time.perf_counter()
        out = predict(payload)
        out['server_ms'] = round((time.perf_counter() - t0) * 1000, 1)
        self._json(out)


def main():
    port = 8765
    for p in range(port, port + 12):
        try:
            srv = ThreadingHTTPServer(('127.0.0.1', p), Handler)
            port = p
            break
        except OSError:
            continue
    else:
        raise SystemExit('没有可用端口')
    url = f'http://127.0.0.1:{port}/'
    print(f'[启动] 路线B 高潜力实时检测器：{url}')
    print(f'[启动] 模型已常驻内存（boot {BOOT_MS:.0f} ms）；Ctrl+C 退出')
    threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print('\n[停止] 已退出')


if __name__ == '__main__':
    main()
