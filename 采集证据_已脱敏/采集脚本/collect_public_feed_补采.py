#!/usr/bin/env python3
"""路线B公开同城feed采集：无登录、无签名、不绕过验证码，分批持久化。"""
import concurrent.futures
import hashlib
import json
import os
import re
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import requests

WORK = Path('/mnt/agents/output/路线B_补采52工作')
BATCH_DIR = WORK / '候选批次'
LOG_DIR = WORK / '请求日志批次'
MANIFEST_DIR = WORK / '批次清单'
SEEN = WORK / '已见视频ID.txt'
STATE = WORK / '采集状态.json'
TZ = ZoneInfo('Asia/Shanghai')
T = datetime(2026, 12, 30, tzinfo=TZ)
START = datetime(2026, 12, 16, tzinfo=TZ)
END = datetime(2026, 12, 24, tzinfo=TZ)
TARGET = 180
MAX_REQUESTS = 700
PLACES = [
    ('北京', '100000', 116.3109, 39.9925), ('上海', '310000', 121.503, 31.297),
    ('杭州', '330000', 120.127, 30.263), ('武汉', '420000', 114.355, 30.536),
    ('广州', '440000', 113.298, 23.096), ('深圳', '440000', 113.936, 22.532),
    ('成都', '510000', 104.063, 30.631), ('重庆', '500000', 106.466, 29.564),
    ('西安', '610000', 108.983, 34.246), ('郑州', '410000', 113.535, 34.813),
    ('济南', '370000', 117.056, 36.675), ('青岛', '370000', 120.384, 36.075),
    ('天津', '120000', 117.164, 39.102), ('哈尔滨', '230000', 126.635, 45.752),
    ('长春', '220000', 125.279, 43.882), ('沈阳', '210000', 123.419, 41.766),
    ('大连', '210000', 121.531, 38.889), ('南宁', '450000', 108.289, 22.838),
    ('长沙', '430000', 112.944, 28.180), ('昆明', '530000', 102.853, 24.825),
    ('贵阳', '520000', 106.677, 26.445), ('乌鲁木齐', '650000', 87.619, 43.768),
    ('呼和浩特', '150000', 111.686, 40.814), ('海口', '460000', 110.328, 20.058),
    ('苏州', '320000', 120.637, 31.306), ('南昌', '360000', 115.805, 28.654),
    ('福州', '350000', 119.198, 26.063), ('厦门', '350000', 118.094, 24.438),
    ('兰州', '620000', 103.859, 36.044), ('南京', '320000', 118.778, 32.054),
    ('合肥', '340000', 117.273, 31.817), ('太原', '140000', 112.548, 37.861),
    ('石家庄', '130000', 114.514, 38.042), ('温州', '330000', 120.672, 28.000),
    ('汕头', '440000', 116.716, 23.354), ('东莞', '440000', 113.751, 23.021),
    ('洛阳', '410000', 112.454, 34.619), ('徐州', '320000', 117.184, 34.261),
    ('咸阳', '610000', 108.708, 34.329), ('拉萨', '540000', 91.117, 29.650),
]


def load_seen():
    if not SEEN.exists():
        return set()
    return set(SEEN.read_text(encoding='utf-8').splitlines())


def atomic_write(path, data):
    """先完整写入并落盘，再原子替换，避免共享追加文件损坏。"""
    temporary = path.with_name(path.name + '.tmp')
    with temporary.open('wb') as handle:
        handle.write(data)
        handle.flush()
        os.fsync(handle.fileno())
    os.replace(temporary, path)


def candidate_count():
    total = 0
    if not MANIFEST_DIR.exists():
        return total
    for path in MANIFEST_DIR.glob('*.json'):
        manifest = json.loads(path.read_text(encoding='utf-8'))
        total += int(manifest.get('rows', 0))
    return total


def write_batch(batch, new_rows, logs):
    """候选、日志和清单均按请求批次独立保存；清单带SHA-256。"""
    batch_id = f'req_{batch[0][0]:06d}_{batch[-1][0]:06d}'
    candidate_name = f'{batch_id}.jsonl'
    log_name = f'{batch_id}.jsonl'
    candidate_data = ''.join(json.dumps(row, ensure_ascii=False) + '\n' for row in new_rows).encode('utf-8')
    log_data = ''.join(json.dumps(row, ensure_ascii=False) + '\n' for row in logs).encode('utf-8')
    candidate_path = BATCH_DIR / candidate_name
    log_path = LOG_DIR / log_name
    if new_rows:
        atomic_write(candidate_path, candidate_data)
    atomic_write(log_path, log_data)
    manifest = {
        'batch_id': batch_id,
        'request_start': batch[0][0],
        'request_end_inclusive': batch[-1][0],
        'rows': len(new_rows),
        'candidate_file': f'候选批次/{candidate_name}' if new_rows else None,
        'candidate_sha256': hashlib.sha256(candidate_data).hexdigest() if new_rows else None,
        'request_log_file': f'请求日志批次/{log_name}',
        'request_log_sha256': hashlib.sha256(log_data).hexdigest(),
        'request_log_rows': len(logs),
        'created_at': datetime.now(TZ).isoformat(),
        'origin': '公开同城feed分批采集',
    }
    atomic_write(MANIFEST_DIR / f'{batch_id}.json', json.dumps(manifest, ensure_ascii=False, indent=2).encode('utf-8'))


def fetch(task):
    req_no, place = task
    name, city, lng, lat = place
    params = {
        'max_cursor': 0, 'min_cursor': 0, 'count': 20, 'feed_style': 1,
        'filter_warn': 0, 'poi_class_code': 0, 'city': city,
        'longitude': lng, 'latitude': lat, 'location_permission': 1,
    }
    try:
        response = requests.get(
            'https://api.amemv.com/aweme/v1/nearby/feed/', params=params,
            headers={'User-Agent': 'okhttp/3.10.0.1'}, timeout=40,
        )
        payload = response.json()
        return {'req_no': req_no, 'place': name, 'http': response.status_code,
                'status_code': payload.get('status_code'), 'items': payload.get('aweme_list') or [],
                'params': params, 'error': None}
    except Exception as exc:
        return {'req_no': req_no, 'place': name, 'http': None, 'status_code': None,
                'items': [], 'params': params, 'error': str(exc)[:200]}


def extract(item, result):
    aid = str(item.get('aweme_id') or '')
    timestamp = item.get('create_time')
    if not aid or not timestamp:
        return None
    published = datetime.fromtimestamp(int(timestamp), TZ)
    if not (START <= published < END):
        return None
    desc = item.get('desc') or ''
    if len(re.sub(r'\s+', '', desc)) < 8:
        return None
    stats = item.get('statistics') or {}
    author = item.get('author') or {}
    video = item.get('video') or {}
    commerce = item.get('commerce_info') or {}
    return {
        'aweme_id': aid,
        'desc': desc,
        'published_at': published.isoformat(),
        'collected_at': T.isoformat(),
        'author_nickname': author.get('nickname'),
        'author_uid_hash': __import__('hashlib').sha256(str(author.get('uid') or '').encode()).hexdigest()[:16],
        'duration_ms': video.get('duration'),
        'digg_count': stats.get('digg_count'),
        'comment_count': stats.get('comment_count'),
        'share_count': stats.get('share_count'),
        'collect_count': stats.get('collect_count'),
        'is_ad': bool(item.get('is_ads') or commerce.get('is_ad')),
        'source_name': '抖音公开同城feed',
        'source_url': f'https://www.douyin.com/video/{aid}',
        'request_place': result['place'],
        'request_params': result['params'],
        'raw_item': item,
    }


def main():
    for directory in (BATCH_DIR, LOG_DIR, MANIFEST_DIR):
        directory.mkdir(parents=True, exist_ok=True)
    seen = load_seen()
    start_req = 0
    if STATE.exists():
        start_req = json.loads(STATE.read_text(encoding='utf-8')).get('requests_done', 0)
    tasks = [(i, PLACES[i % len(PLACES)]) for i in range(start_req, MAX_REQUESTS)]
    total_candidates = candidate_count()
    print(f'初始候选={total_candidates}，已见ID={len(seen)}，从请求{start_req}继续', flush=True)
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
        for offset in range(0, len(tasks), 10):
            batch = tasks[offset:offset + 10]
            results = list(pool.map(fetch, batch))
            new_rows = []
            logs = []
            for result in results:
                items = result.pop('items')
                logs.append({**result, 'items': len(items), 'time': datetime.now(TZ).isoformat()})
                for item in items:
                    aid = str(item.get('aweme_id') or '')
                    if not aid or aid in seen:
                        continue
                    seen.add(aid)
                    row = extract(item, result)
                    if row:
                        new_rows.append(row)
            write_batch(batch, new_rows, logs)
            total_candidates += len(new_rows)
            atomic_write(SEEN, ('\n'.join(sorted(seen)) + '\n').encode('utf-8'))
            done = max(x['req_no'] for x in logs) + 1
            state = {'requests_done': done, 'seen_unique': len(seen),
                     'recent_candidates': total_candidates, 'target': TARGET,
                     'last_batch_new': len(new_rows), 'updated_at': datetime.now(TZ).isoformat(),
                     'storage': '每批独立JSONL＋SHA-256清单'}
            atomic_write(STATE, json.dumps(state, ensure_ascii=False, indent=2).encode('utf-8'))
            print(json.dumps(state, ensure_ascii=False), flush=True)
            if total_candidates >= TARGET:
                break
            time.sleep(0.5)
    print(f'采集结束：候选={total_candidates}，请求={STATE.read_text(encoding="utf-8")}', flush=True)


if __name__ == '__main__':
    main()
