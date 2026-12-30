#!/usr/bin/env python3
"""从公开feed近期候选原始记录构建路线B正式样本、排除记录和DATA_CARD。"""
import hashlib
import json
import random
import re
from collections import Counter
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

WORK = Path('/mnt/agents/output/路线B_采集工作')
BATCH_DIR = WORK / '候选批次'
MANIFEST_DIR = WORK / '批次清单'
OUT = Path('/mnt/agents/output')
TZ = ZoneInfo('Asia/Shanghai')
SEED = 20261229
TARGET = 360
NAVY = '173F5F'
BLUE = '0064E6'
WHITE = 'FFFFFF'
BLACK = '17202A'
GREY = '667085'
PALE = 'EAF2FF'
YELLOW = 'FFF6DC'
THIN = Side(style='thin', color='D9DEE5')

EXCLUSIONS = [
    ('平台广告', lambda text, row: row.get('is_ad')),
    ('游戏或虚拟内容', lambda text, row: re.search(r'游戏|手游|电竞|塔防|少女前线|原神|王者荣耀|和平精英|蛋仔|二次元|动漫|动画|漫画|AI动画|ai动画|AI绘画|AI生成', text)),
    ('影视娱乐或混剪', lambda text, row: re.search(r'电影|电视剧|影视|混剪|综艺|明星|偶像|追星|饭圈|娱乐圈|剪辑素材|搬运|转载|侵删', text)),
    ('纯新闻资讯', lambda text, row: re.search(r'新闻|通报|警方|央视|人民日报|电视台|广播电台|突发|快讯|头条|记者|编辑|审核|热搜第一', text)),
    ('营销推广', lambda text, row: re.search(r'直播带货|团购优惠|促销|秒杀|旗舰店|下单|课程销售|招生简章|加盟|二手房|楼盘|购车|报价|厂家直销|批发|二手机|数码店', text)),
]


def clean_text(text):
    return ' '.join((text or '').split())


def subtype(text):
    rules = [
        ('校园青年', r'校园|大学|学生|宿舍|食堂|高考|考研|军训|毕业|青春|中学|高中|小学|操场|同学|老师'),
        ('美食与探店', r'美食|探店|好吃|餐厅|饭店|烧烤|火锅|小吃|奶茶|咖啡|面馆|牛杂|食堂|做菜|家常饭'),
        ('乡村与三农', r'农村|乡村|村里|三农|农活|种植|养殖|田园|庄稼|果农|菜地|柴火'),
        ('方言与地域文化', r'方言|地域文化|老乡|民俗|戏曲|秦腔|琼剧|同城|本地人|家乡话'),
        ('旅行与城市体验', r'旅游|旅行|景点|打卡|攻略|夜景|公园|酒店|民宿|老街|爬山|周边游'),
        ('家庭与情感日常', r'家庭|孩子|婚姻|婚礼|夫妻|父母|妈妈|爸爸|女儿|儿子|恋爱|情感|相亲'),
        ('工作与职业生活', r'工作|上班|打工|工地|工厂|司机|师傅|员工|老板|摆摊|开店|创业'),
        ('才艺与运动', r'篮球|足球|运动|健身|舞蹈|手势舞|唱歌|音乐|乐器|摄影|骑行|跑步|书法|手工'),
    ]
    for name, pattern in rules:
        if re.search(pattern, text):
            return name
    return '城市与其他生活'


def exclusion_reason(row):
    text = row['desc']
    for name, test in EXCLUSIONS:
        if test(text, row):
            return name
    author = row.get('author_nickname') or ''
    if re.search(r'新闻|电视台|日报|晚报|广播|融媒体|周刊|快报|资讯|客户端', author):
        return '媒体账号内容'
    return ''


def load_rows():
    """只读取带清单且哈希匹配的独立批次；异常共享文件不参与构建。"""
    rows = []
    batch_files = []
    combined_hash = hashlib.sha256()
    manifest_paths = sorted(MANIFEST_DIR.glob('*.json'))
    if not manifest_paths:
        raise SystemExit('没有候选批次清单，不能构建正式样本。')
    for manifest_path in manifest_paths:
        manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
        expected_rows = int(manifest.get('rows', 0))
        if not expected_rows:
            continue
        relative = manifest.get('candidate_file')
        if not relative:
            raise ValueError(f'{manifest_path.name}缺少候选文件路径')
        candidate = (WORK / relative).resolve()
        if candidate.parent != BATCH_DIR.resolve():
            raise ValueError(f'{manifest_path.name}包含越界路径')
        data = candidate.read_bytes()
        actual_hash = hashlib.sha256(data).hexdigest()
        if actual_hash != manifest.get('candidate_sha256'):
            raise ValueError(f'{candidate.name}哈希不匹配，停止构建')
        batch_rows = [json.loads(line) for line in data.decode('utf-8').splitlines() if line.strip()]
        if len(batch_rows) != expected_rows:
            raise ValueError(f'{candidate.name}行数与清单不一致')
        for row in batch_rows:
            row['_batch_id'] = manifest['batch_id']
        rows.extend(batch_rows)
        batch_files.append(relative)
        combined_hash.update(data)
    source_info = {
        'manifest_count': len(manifest_paths),
        'nonempty_batch_count': len(batch_files),
        'batch_files': batch_files,
        'combined_sha256': combined_hash.hexdigest(),
    }
    seen_ids, seen_text = set(), set()
    prepared = []
    for row in rows:
        aid = row['aweme_id']
        text = clean_text(row['desc'])
        normalized = re.sub(r'\s+', '', text)
        reason = ''
        if aid in seen_ids:
            reason = '重复视频ID'
        elif normalized in seen_text:
            reason = '重复文案'
        elif len(normalized) < 8:
            reason = '去空白不足8字'
        elif any(row.get(k) is None for k in ('digg_count', 'comment_count', 'share_count')):
            reason = '关键互动字段缺失'
        else:
            reason = exclusion_reason(row)
        seen_ids.add(aid)
        seen_text.add(normalized)
        item = dict(row)
        item['clean_desc'] = text
        item['char_count'] = len(normalized)
        item['exclusion_reason'] = reason
        item['collect_count_filled'] = int(row.get('collect_count') or 0)
        prepared.append(item)
    return prepared, source_info


def sheet_style(ws, widths):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    for i, width in widths.items():
        ws.column_dimensions[get_column_letter(i)].width = width


def header(ws, row, columns):
    for col, value in enumerate(columns, 1):
        cell = ws.cell(row, col, value)
        cell.fill = PatternFill('solid', fgColor=NAVY)
        cell.font = Font(name='Microsoft YaHei', size=10, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = 32


def body(ws, row, col, value, wrap=False):
    cell = ws.cell(row, col, value)
    cell.font = Font(name='Microsoft YaHei', size=10, color=BLACK)
    cell.alignment = Alignment(vertical='top', wrap_text=wrap)
    cell.border = Border(bottom=THIN)
    return cell


def main():
    rows, source_info = load_rows()
    eligible = [x for x in rows if not x['exclusion_reason']]
    excluded = [x for x in rows if x['exclusion_reason']]
    if len(eligible) < 300:
        raise SystemExit(f'有效样本仅{len(eligible)}条，不足300；未生成正式工作簿，需继续采集。')
    eligible.sort(key=lambda x: (x['published_at'], x['aweme_id']))
    random.Random(SEED).shuffle(eligible)
    selected = eligible[:TARGET]
    selected.sort(key=lambda x: (x['published_at'], x['aweme_id']))
    for index, row in enumerate(selected, 1):
        row['sample_id'] = f'R{index:03d}'

    wb = Workbook()
    report = wb.active
    report.title = '数据说明'
    data = wb.create_sheet('正式样本')
    removed = wb.create_sheet('排除记录')
    rules = wb.create_sheet('标签与划分')
    stats = wb.create_sheet('采集统计')

    columns = ['样本编号', '视频ID', '内容_原文', '内容_清洗', '题材子类', '作者分组ID', '发布时间', '采集时间',
               '观察天数', '时长(秒)', '点赞', '评论', '转发', '收藏', 'Source Name', 'Source URL',
               '高潜力标签（后续生成）', '数据用途']
    header(data, 1, columns)
    for r, row in enumerate(selected, 2):
        published = datetime.fromisoformat(row['published_at'])
        collected = datetime.fromisoformat(row['collected_at'])
        duration = row.get('duration_ms')
        values = [row['sample_id'], row['aweme_id'], row['desc'], row['clean_desc'], subtype(row['clean_desc']),
                  row['author_uid_hash'], published.replace(tzinfo=None), collected.replace(tzinfo=None),
                  (collected.date() - published.date()).days,
                  round(duration / 1000, 1) if duration else None, row['digg_count'], row['comment_count'],
                  row['share_count'], row['collect_count_filled'], row['source_name'], row['source_url'], None,
                  '正式样本；待按时间划分']
        for c, value in enumerate(values, 1):
            body(data, r, c, value, c in (3, 4, 16, 18))
        data.cell(r, 7).number_format = 'yyyy-mm-dd hh:mm'
        data.cell(r, 8).number_format = 'yyyy-mm-dd hh:mm'
        for c in (11, 12, 13, 14):
            data.cell(r, c).number_format = '#,##0'
        data.row_dimensions[r].height = 46
    data.freeze_panes = 'A2'
    data.auto_filter.ref = f'A1:R{len(selected)+1}'
    sheet_style(data, {1: 11, 2: 22, 3: 55, 4: 55, 5: 20, 6: 18, 7: 20, 8: 20, 9: 12, 10: 12,
                       11: 14, 12: 14, 13: 14, 14: 14, 15: 22, 16: 50, 17: 22, 18: 24})

    header(removed, 1, ['视频ID', '内容', '排除原因', '发布时间', 'Source URL'])
    for r, row in enumerate(excluded, 2):
        values = [row['aweme_id'], row['clean_desc'], row['exclusion_reason'],
                  datetime.fromisoformat(row['published_at']).replace(tzinfo=None), row['source_url']]
        for c, value in enumerate(values, 1):
            body(removed, r, c, value, c in (2, 3, 5))
        removed.cell(r, 4).number_format = 'yyyy-mm-dd hh:mm'
        removed.row_dimensions[r].height = 42
    removed.freeze_panes = 'A2'
    removed.auto_filter.ref = f'A1:E{len(excluded)+1}'
    sheet_style(removed, {1: 22, 2: 70, 3: 24, 4: 20, 5: 50})

    report.merge_cells('B2:I2')
    report['B2'] = '路线B｜同城真实生活UGC正式样本'
    report['B2'].font = Font(name='Microsoft YaHei', size=20, bold=True, color=NAVY)
    report.row_dimensions[2].height = 42
    report.merge_cells('B3:I3')
    report['B3'] = '历史视频回溯 · 发布后7—14天观察窗 · 公开同城feed · 可回源'
    report['B3'].font = Font(name='Microsoft YaHei', size=11, color=GREY)
    count_excluded_formula = f"=COUNTA('排除记录'!A2:A{len(excluded)+1})"
    kpis = [
        (5, 'B', '时间窗候选', len(rows), 'E', '正式样本', f'=COUNTA(\'正式样本\'!A2:A{len(selected)+1})'),
        (7, 'B', '排除样本', count_excluded_formula, 'E', '是否达到300条', f'=IF(F5>=300,"通过","未通过")'),
        (9, 'B', '采集日', '2026-12-29', 'E', '发布时间窗', '2026-12-15—2026-12-22'),
        (11, 'B', '随机种子', SEED, 'E', '观察窗口', '发布后7—14天'),
    ]
    for r, c1, l1, v1, c2, l2, v2 in kpis:
        for c, label, value in ((c1, l1, v1), (c2, l2, v2)):
            vc = get_column_letter(ord(c) - 64 + 1)
            report[f'{c}{r}'] = label
            report[f'{c}{r}'].font = Font(name='Microsoft YaHei', size=10, color=GREY)
            report[f'{vc}{r}'] = value
            report[f'{vc}{r}'].font = Font(name='Microsoft YaHei', size=16, bold=True, color=NAVY)
            report[f'{vc}{r}'].fill = PatternFill('solid', fgColor=PALE)
            report[f'{vc}{r}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            report.row_dimensions[r].height = 40
    notes = [
        ('研究任务', '仅用发布前可获得的文案和元数据，预测后续固定窗口内的高互动潜力，用于人工选题初筛。'),
        ('输入边界', '点赞、评论、转发、收藏只用于后续生成目标Y，不作为输入X；作者与链接也不作为输入。'),
        ('收藏字段', '公开接口省略collect_count时按0补齐，并在DATA_CARD中披露；其他关键互动字段缺失则剔除。'),
        ('抽样说明', 'feed结果动态变化。本文件是2026-12-29采集快照，配合请求日志与原始记录复现本次数据，而非保证重新请求返回相同内容。'),
        ('筛选说明', '按公开来源和透明排除规则筛选；排除记录逐条保留。未将“高互动”解释为优质内容或因果结果。'),
        ('当前阶段', '正式样本与数据底座完成；高潜力标签须在训练集划分后生成，尚未报告模型成绩。'),
        ('采集完整性', '早期共享文件损坏后仅恢复60条完整记录；其余不可恢复内容未猜测或补造。正式构建只读取哈希和行数均通过的独立批次。'),
    ]
    for r, (label, text) in enumerate(notes, 14):
        body(report, r, 2, label, True)
        report.merge_cells(start_row=r, start_column=3, end_row=r, end_column=9)
        body(report, r, 3, text, True)
        report.row_dimensions[r].height = 42
    sheet_style(report, {1: 3, 2: 22, 3: 18, 4: 18, 5: 22, 6: 20, 7: 18, 8: 18, 9: 18})

    rule_rows = [
        ('输入X', '内容_清洗、题材子类；时长可作后续增量实验', '互动指标、作者、视频ID、链接禁止输入'),
        ('目标Y', '发布后固定窗口内的高互动潜力', '不等于优质内容、社区价值或必然爆款'),
        ('综合得分', '四项互动在训练集中的经验百分位等权平均', 'S≥0.70为高潜力'),
        ('训练集', '较早60%；拟合互动参照分布、文本特征和模型', '不得查看测试集分布'),
        ('验证集', '中间20%；用于模型和分类阈值选择', '沿用训练集互动参照分布'),
        ('测试集', '较晚20%；最终只评估一次', '不得按测试集重新计算前30%'),
        ('作者约束', '同一作者尽量留在同一数据侧', '作者分组ID只用于划分，不进入模型'),
        ('评估重点', 'PR-AUC、F1、精确率、召回率、Precision@K', '同时报告混淆矩阵和误判案例'),
    ]
    header(rules, 1, ['事项', '规则', '边界'])
    for r, values in enumerate(rule_rows, 2):
        for c, value in enumerate(values, 1):
            body(rules, r, c, value, True)
        rules.row_dimensions[r].height = 46
    sheet_style(rules, {1: 24, 2: 75, 3: 65})

    state_path = WORK / '采集状态.json'
    state = json.loads(state_path.read_text(encoding='utf-8')) if state_path.exists() else {}
    stats_rows = [
        ('公开请求次数', state.get('requests_done')),
        ('请求中去重视频数', state.get('seen_unique')),
        ('符合时间窗且文案合格的候选', len(rows)),
        ('规则排除', len(excluded)),
        ('正式样本', len(selected)),
        ('随机抽取上限', TARGET),
        ('随机种子', SEED),
        ('采集接口', 'https://api.amemv.com/aweme/v1/nearby/feed/'),
        ('采集方式', '公开参数；无登录、无签名、不绕过验证码；最多4并发'),
        ('候选清单数', source_info['manifest_count']),
        ('非空候选批次数', source_info['nonempty_batch_count']),
        ('批次合并SHA-256', source_info['combined_sha256']),
        ('完整性规则', '仅读取哈希与行数均匹配的独立批次；异常共享文件不参与'),
        ('完整性事件', '早期共享文件前8MiB为空字节，仅恢复60条完整记录；其余不可恢复内容未补造'),
        ('正式候选构成', '482条＝故障恢复60条＋后续分批采集422条；全部通过行数与SHA-256核验'),
    ]
    header(stats, 1, ['统计项', '值'])
    for r, values in enumerate(stats_rows, 2):
        body(stats, r, 1, values[0], True)
        body(stats, r, 2, values[1], True)
        stats.row_dimensions[r].height = 34
    sheet_style(stats, {1: 34, 2: 110})
    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = BLUE
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'
    xlsx_path = OUT / '路线B_同城真实生活UGC_正式样本.xlsx'
    wb.save(xlsx_path)

    raw_path = OUT / '路线B_正式样本原始记录.jsonl'
    with raw_path.open('w', encoding='utf-8') as f:
        for row in selected:
            f.write(json.dumps(row, ensure_ascii=False) + '\n')

    reason_counts = Counter(x['exclusion_reason'] for x in excluded)
    subtype_counts = Counter(subtype(x['clean_desc']) for x in selected)
    card = f"""# DATA_CARD — 路线B同城真实生活UGC选题潜力数据集

## 任务与单元

- 任务：使用历史公开视频模拟发布前选题判断，预测发布后7—14天内的高互动潜力。
- 分析单元：一行一条历史公开视频；单人项目。
- 正式圈层：同城真实生活UGC。游戏、动画、影视混剪、纯新闻、营销推广、重复搬运等按规则排除。
- 当前阶段：正式样本构建完成，尚未训练或报告模型成绩。

## 来源与时间

- 来源：抖音公开同城feed接口 `https://api.amemv.com/aweme/v1/nearby/feed/`。
- 采集日：2026-12-29；发布时间窗：2026-12-15至2026-12-22。
- 访问方式：公开参数，无登录、无签名、不绕过验证码。
- 每条保留Source Name、Source URL和公开视频ID；原始请求参数与日志另存。
- feed内容动态变化，本数据是采集时点快照，复现指根据已保存原始记录重建相同输出，不承诺重新请求得到相同feed。

## 样本组成

| 指标 | 数量 |
|---|---:|
| 请求中去重视频 | {state.get('seen_unique')} |
| 符合时间窗与基础文案要求的候选 | {len(rows)} |
| 排除 | {len(excluded)} |
| 正式样本 | {len(selected)} |

正式样本随机抽取上限为{TARGET}，随机种子为{SEED}；若合格候选不足上限，则保留全部合格候选。样本按发布时间和视频ID排序后编号R001起。

### 排除原因分布

{chr(10).join(f'- {name}：{count}条' for name, count in sorted(reason_counts.items()))}

### 正式样本题材子类

{chr(10).join(f'- {name}：{count}条' for name, count in sorted(subtype_counts.items()))}

## 清洗与字段规则

1. 视频ID和规范化文案去重；去空白不足8字剔除。
2. 点赞、评论、转发缺失时剔除；收藏字段被接口省略时按0补齐，其他字段不随意估算。
3. 保留原文和轻清洗文案；轻清洗只压缩空白，不删除话题或改写。
4. 作者使用UID的SHA-256前16位作为分组ID，不在正式展示中公开作者昵称。
5. 题材子类由公开文案的固定关键词规则生成，后续可人工复核，但不得根据模型成绩随意调整。

## 无泄漏约束

- 当前候选输入为内容_清洗（含原话题）与题材子类，时长只用于后续增量实验；点赞、评论、转发、收藏只用于生成目标Y与最终评估。
- 作者、视频ID、链接、请求地点和推荐位置不进入模型输入。
- 后续按时间划分60%训练、20%验证、20%测试，同一作者尽量不分跨不同数据侧。
- 综合互动得分S为四项互动在训练集中的经验百分位等权平均；S≥0.70标记高潜力。
- 验证和测试必须沿用训练集参照分布，不能按各自分布重新计算前30%。

## 已知边界

1. 同城feed不是全平台概率抽样，结果不能外推为整个抖音或所有UGC。
2. 观察窗为发布后7—14天的区间，并非每条恰好7天；统一采集日只能缩小、不能彻底消除曝光时长差异。
3. 公开接口未提供作者后台播放量，play_count不作为结果指标。
4. 视频可能下架或改变权限；采集后公开可访问性会变化。
5. 题材子类和排除规则是操作性定义，可能存在误判，排除记录供复核。
6. 高互动不等于优质、利他或安全，模型只能用于人工初筛，不能替代内容审核。

## 采集完整性事件

- 早期共享追加文件的稳定故障快照中，前8 MiB为空字节；仅将之后可完整解析且视频ID唯一的60条记录封存为恢复批次。
- 请求日志只保留结果数量，无法还原丢失视频内容；不可恢复记录未猜测、未补造，也不计入正式候选。
- 后续改为每批独立JSONL、原子写入和SHA-256清单。本次482条候选由恢复批次60条与后续分批采集422条构成，构建时逐批验证行数与哈希。
- 故障原件和快照仅用于审计，不属于正式构建输入。

## 复现文件

- `路线B_同城真实生活UGC_正式样本.xlsx`
- `路线B_正式样本原始记录.jsonl`
- `候选批次/`、`批次清单/`、`请求日志批次/`与`已见视频ID.txt`
- 每个非空候选批次均记录行数和SHA-256；构建时逐批验证，异常共享文件不参与。
- `collect_public_feed.py`（采集）与`build_formal_dataset.py`（清洗构建）

"""
    (OUT / 'DATA_CARD_路线B.md').write_text(card, encoding='utf-8')
    print(json.dumps({'candidates': len(rows), 'excluded': len(excluded), 'selected': len(selected),
                      'reason_counts': reason_counts, 'subtype_counts': subtype_counts,
                      'combined_sha256': source_info['combined_sha256']}, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
