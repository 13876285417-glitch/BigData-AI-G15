from pathlib import Path
from copy import copy
from datetime import datetime
from collections import Counter
import argparse
import hashlib
import json
import re

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image, ImageStat

WORK = Path(__file__).resolve().parent
DEFAULT_BASE = WORK / '最终编辑' / '路线B_同城真实生活UGC_第三轮抽审版.xlsx'
DEFAULT_OUT = WORK / '路线B_同城真实生活UGC_补样后300条有效版.xlsx'
REVIEW_DATE = datetime(2026, 12, 30)

REJECTED = {
    'N027': ('画面与文案不一致', '双时点画面为桌面猫咪，无法对应原工作与生活文案的主体，按主体不一致剔除。'),
    'N033': ('画面与文案不一致', '双时点画面均为成年女性户外内容，无法对应幼儿学走路文案，按主体不一致剔除。'),
    'N080': ('营销推广', '画面集中展示烫发、染发价格及促销信息，营销推广为主体。'),
    'N143': ('来源无法确认', '双时点取帧均为全黑画面，无法确认有效视频内容，不为凑数保留。'),
    'N150': ('游戏或虚拟内容', '文案为健身主题，但画面为动画或插画人物，属于虚拟内容。'),
    'N170': ('画面与文案不一致', '双时点画面为室内抽屉和袜子，与蓝莓产地文案主体不一致。'),
}


def automatic_subtype(text):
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


def naive(iso_text):
    return datetime.fromisoformat(iso_text).replace(tzinfo=None)


def frame_stats(path):
    with Image.open(path) as image:
        image.verify()
    with Image.open(path) as image:
        stat = ImageStat.Stat(image.convert('L').resize((64, 64)))
        return stat.mean[0], stat.stddev[0]


def set_body_style(cell, template, wrap=False, center=False):
    cell._style = copy(template._style)
    cell.alignment = Alignment(
        horizontal='center' if center else None,
        vertical='center' if center else 'top',
        wrap_text=wrap,
    )


def add_review_sheet(wb, name, headers, rows, widths, result_col, template_sheet):
    if name in wb.sheetnames:
        del wb[name]
    sheet = wb.create_sheet(name)
    for col, value in enumerate(headers, 1):
        sheet.cell(1, col, value)
        set_body_style(sheet.cell(1, col), template_sheet['S1'], wrap=True, center=True)
    sheet.row_dimensions[1].height = 34
    for row_index, values in enumerate(rows, 2):
        for col, value in enumerate(values, 1):
            sheet.cell(row_index, col, value)
            set_body_style(
                sheet.cell(row_index, col), template_sheet.cell(2, 18),
                wrap=col in (3, 5, 6, 7, 10, 11, 12, 13),
            )
        sheet.row_dimensions[row_index].height = 54
    last_row = len(rows) + 1
    last_col = len(headers)
    sheet.freeze_panes = 'C2'
    sheet.auto_filter.ref = f'A1:{chr(64 + last_col)}{last_row}'
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.tabColor = '0064E6'
    for col, width in zip([chr(64 + i) for i in range(1, last_col + 1)], widths):
        sheet.column_dimensions[col].width = width
    result_range = f'{result_col}2:{result_col}{last_row}'
    rules = [
        ('保留', 'E8F5E9', '237804'),
        ('通过并入选', 'E8F5E9', '237804'),
        ('通过但未入选', 'EAF2FF', '175CD3'),
        ('剔除', 'FDECEA', 'B42318'),
    ]
    for value, fill, color in rules:
        sheet.conditional_formatting.add(
            result_range,
            FormulaRule(
                formula=[f'${result_col}2="{value}"'],
                fill=PatternFill('solid', fgColor=fill),
                font=Font(color=color),
            ),
        )
    return sheet


def main(base_path, out_path):
    first = json.loads((WORK / '第一轮183条复核.json').read_text(encoding='utf-8'))
    second = json.loads((WORK / '第二轮来源与画面60条.json').read_text(encoding='utf-8'))
    assert len(first) == 183 and len(second) == 60
    assert len({x['aweme_id'] for x in first}) == 183
    assert {x['review_id'] for x in second} == {x['review_id'] for x in first if x['first_result'] == '保留'}
    assert set(REJECTED) <= {x['review_id'] for x in second}

    passed = [x for x in second if x['review_id'] not in REJECTED]
    selected = passed[:52]
    backups = passed[52:]
    selected_ids = {x['review_id'] for x in selected}
    backup_ids = {x['review_id'] for x in backups}
    sample_ids = {x['review_id']: f'R{index + 360:03d}' for index, x in enumerate(selected, 1)}
    assert len(selected) == 52 and len(backups) == 2

    wb = load_workbook(base_path)
    ws = wb['正式样本']
    assert ws.max_row == 361 and ws.max_column == 24
    assert ws.cell(361, 1).value == 'R360'

    # 不覆盖原360条；新增52条按已通过筛选的N编号顺序追加。
    old_ids = {str(ws.cell(row, 2).value) for row in range(2, 362)}
    old_texts = {re.sub(r'\s+', '', ws.cell(row, 4).value or '') for row in range(2, 362)}
    new_ids = {str(x['aweme_id']) for x in selected}
    assert not old_ids & new_ids and len(new_ids) == 52
    new_texts = [re.sub(r'\s+', '', x['text']) for x in selected]
    assert len(set(new_texts)) == 52 and not old_texts & set(new_texts)

    second_output = []
    for item in second:
        review_id = item['review_id']
        frame_files = [WORK / '画面' / Path(path).name for path in item['frame_paths']]
        stats = [frame_stats(path) for path in frame_files]
        valid_frames = sum(1 for mean, stddev in stats if stddev >= 3)
        share_url = f"https://www.iesdouyin.com/share/video/{item['aweme_id']}/"
        record = {key: value for key, value in item.items() if key != 'raw'}
        record['frame_paths'] = [str(Path('画面') / path.name) for path in frame_files]
        record['public_share_url'] = share_url
        record['valid_frames'] = valid_frames
        if review_id in REJECTED:
            reason, note = REJECTED[review_id]
            result = '剔除'
            source_status = '黑屏无法确认' if review_id == 'N143' else '视频可复核'
            sample_id = None
            if review_id == 'N143':
                assert valid_frames == 0
        else:
            reason = None
            source_status = '视频可复核'
            assert valid_frames >= 1
            note = '双时点画面与文案主体一致，未发现明确营销、搬运或虚拟内容等排除项。'
            if review_id in selected_ids:
                result = '通过并入选'
                sample_id = sample_ids[review_id]
                note += f' 正式追加为{sample_id}。'
            else:
                result = '通过但未入选'
                sample_id = None
                note += ' 本次只需补足52条，列为备选，未写入主表。'
        record.update({
            'source_status': source_status,
            'second_result': result,
            'second_reason': reason,
            'second_note': note,
            'sample_id': sample_id,
        })
        second_output.append(record)

    second_by_id = {x['review_id']: x for x in second_output}
    raw_output = []
    for index, item in enumerate(selected, 1):
        row_index = 361 + index
        review = second_by_id[item['review_id']]
        raw = item['raw']
        published = naive(item['published_at'])
        collected = naive(item['collected_at'])
        duration = raw.get('duration_ms')
        values = [
            sample_ids[item['review_id']], str(item['aweme_id']), raw['desc'], item['text'],
            automatic_subtype(item['text']), raw['author_uid_hash'], published, collected,
            (collected.date() - published.date()).days,
            round(duration / 1000, 1) if duration else None,
            raw['digg_count'], raw['comment_count'], raw['share_count'], int(raw.get('collect_count') or 0),
            raw['source_name'], raw['source_url'], None, '正式样本；待按时间划分',
            '保留', None, item['subtype'], '视频可复核',
            '补采第一轮：文案属于真实生活UGC且未触发排除项；第二轮：' + review['second_note'], REVIEW_DATE,
        ]
        assert len(values) == 24
        for col, value in enumerate(values, 1):
            ws.cell(row_index, col, value)
            set_body_style(
                ws.cell(row_index, col), ws.cell(2, col),
                wrap=col in (3, 4, 16, 18, 20, 21, 23),
            )
        ws.cell(row_index, 7).number_format = 'yyyy-mm-dd hh:mm'
        ws.cell(row_index, 8).number_format = 'yyyy-mm-dd hh:mm'
        ws.cell(row_index, 24).number_format = 'yyyy-mm-dd'
        for col in (11, 12, 13, 14):
            ws.cell(row_index, col).number_format = '#,##0'
        ws.row_dimensions[row_index].height = 60
        raw_record = dict(raw)
        raw_record.update({
            'sample_id': sample_ids[item['review_id']],
            'clean_desc': item['text'],
            'collect_count_filled': int(raw.get('collect_count') or 0),
            'first_result': '保留',
            'first_subtype': item['subtype'],
            'second_result': '通过并入选',
            'second_note': review['second_note'],
            'second_valid_frames': review['valid_frames'],
            'public_share_url': review['public_share_url'],
        })
        raw_output.append(raw_record)

    assert ws.max_row == 413
    assert [ws.cell(row, 1).value for row in range(2, 414)] == [f'R{x:03d}' for x in range(1, 413)]
    ws.auto_filter.ref = 'A1:X413'
    ws.freeze_panes = 'A2'
    for validation in ws.data_validations.dataValidation:
        old_range = str(validation.sqref)
        if old_range.endswith('361'):
            validation.sqref = old_range.replace('361', '413')
    existing_rules = [copy(rule) for cf in ws.conditional_formatting for rule in cf.rules]
    ws.conditional_formatting = ConditionalFormattingList()
    for rule in existing_rules:
        ws.conditional_formatting.add('S2:S413', rule)

    report = wb['数据说明']
    report['B5'] = '原批次候选'
    report['C5'] = 482
    report['E5'] = '正式样本（含补采）'
    report['F5'] = '=COUNTA(正式样本!A2:A413)'
    report['B7'] = '原批次规则排除'
    report['E7'] = '有效保留是否达到300'
    report['F7'] = '=IF(C22>=300,"通过","未通过")'
    report['B9'] = '采集批次'
    report['C9'] = '2026-12-29＋2026-12-30'
    report['F9'] = '原12-15—12-22；补12-16—12-23'
    report['C17'] = '两批feed快照分别为2026-12-29与2026-12-30。复现是根据已保存原始记录重建输出，不承诺重新请求返回相同feed。'
    report['C18'] = '原360条经人工复核及第三轮60条画面抽审；补采183条先筛文案，再对60条进行公开视频双时点复核。高互动不等于优质内容。'
    report['C21'] = '原360条第二轮形成256保留、104剔除；第三轮后248保留、111剔除、1待复核。补采第一轮保留60条，第二轮54条通过、6条剔除，其中52条正式入选、2条备选。R101—R360第二轮为AI辅助文案复核；R332待复核不计入有效样本。'
    report['C22'] = '=COUNTIF(正式样本!S2:S413,"保留")'
    report['F22'] = '=COUNTIF(正式样本!S2:S413,"剔除")'
    report['C23'] = '=COUNTIF(正式样本!S2:S413,"待复核")'
    report['F23'] = '=IF(C22>=300,"通过","未通过")'
    for col in ('B', 'C', 'E', 'F'):
        report[f'{col}25']._style = copy(report[f'{col}24']._style)
        report[f'{col}26']._style = copy(report[f'{col}24']._style)
    for row in (25, 26):
        report.row_dimensions[row].height = 40
    report['B25'] = '补采第一轮保留'
    report['C25'] = '=COUNTIF(补采第一轮记录!E2:E184,"保留")'
    report['E25'] = '第二轮通过／正式入选'
    report['F25'] = '=COUNTIF(补采第二轮记录!J2:J61,"通过*")&"／"&COUNTIF(补采第二轮记录!J2:J61,"通过并入选")'
    report['B26'] = '补采第二轮剔除'
    report['C26'] = '=COUNTIF(补采第二轮记录!J2:J61,"剔除")'
    report['E26'] = '有效样本口径'
    report['F26'] = '仅计保留；待复核不计入'
    for cell in ('C25', 'F25', 'C26', 'F26'):
        report[cell].font = Font(name='Microsoft YaHei', size=16, bold=True, color='173F5F')
        report[cell].fill = PatternFill('solid', fgColor='EAF2FF')
        report[cell].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    first_rows = []
    for item in first:
        raw = next(x['raw'] for x in second if x['review_id'] == item['review_id']) if item['first_result'] == '保留' else None
        source_name = raw['source_name'] if raw else '抖音公开同城feed'
        first_rows.append([
            item['review_id'], item['aweme_id'], item['text'], item['first_subtype'], item['first_result'],
            item['first_reason'], naive(item['published_at']), naive(item['collected_at']),
            source_name, item['url'], '是' if item['first_result'] == '保留' else '否',
        ])
    first_sheet = add_review_sheet(
        wb, '补采第一轮记录',
        ['复核编号', '视频ID', '内容_清洗', '第一轮题材', '第一轮结果', '第一轮剔除原因', '发布时间', '采集时间', 'Source Name', 'Source URL', '进入第二轮'],
        first_rows, [12, 22, 62, 20, 15, 24, 20, 20, 22, 50, 15], 'E', ws,
    )
    first_sheet['E1'].comment = Comment('保留只表示文案属于研究范围，不判断是否爆款；全部60条保留项继续接受公开视频画面复核。', 'Kimi')
    for row in range(2, 185):
        first_sheet.cell(row, 7).number_format = 'yyyy-mm-dd hh:mm'
        first_sheet.cell(row, 8).number_format = 'yyyy-mm-dd hh:mm'

    second_rows = []
    for item in second_output:
        second_rows.append([
            item['review_id'], item['aweme_id'], item['text'], item['subtype'], item['url'],
            item['public_share_url'], item['title'], item['valid_frames'], item['source_status'],
            item['second_result'], item['second_reason'], item['sample_id'], item['second_note'],
        ])
    second_sheet = add_review_sheet(
        wb, '补采第二轮记录',
        ['复核编号', '视频ID', '内容_清洗', '第一轮题材', 'Source URL', '公开分享页', '公开页标题', '有效画面数', '来源复核状态', '第二轮结论', '第二轮剔除原因', '正式样本编号', '第二轮备注'],
        second_rows, [12, 22, 58, 20, 45, 52, 45, 13, 18, 18, 24, 16, 72], 'J', ws,
    )
    second_sheet['J1'].comment = Comment('通过并入选：两轮均通过且正式追加；通过但未入选：两轮均通过但列为备选；剔除：画面发现明确问题或无法确认有效内容。', 'Kimi')

    stats = wb['采集统计']
    existing = {stats.cell(row, 1).value: row for row in range(2, stats.max_row + 1)}
    state = json.loads((WORK / '采集状态.json').read_text(encoding='utf-8'))
    manifests = [json.loads(path.read_text(encoding='utf-8')) for path in sorted((WORK / '批次清单').glob('*.json'))]
    nonempty = [x for x in manifests if int(x.get('rows', 0)) > 0]
    for manifest in nonempty:
        candidate = WORK / manifest['candidate_file']
        data = candidate.read_bytes()
        assert len([line for line in data.decode('utf-8').splitlines() if line.strip()]) == int(manifest['rows'])
        assert hashlib.sha256(data).hexdigest() == manifest['candidate_sha256']
    additions = [
        ('正式样本', '=COUNTA(正式样本!A2:A413)'),
        ('补采采集日', '2026-12-30'),
        ('补采发布时间窗', '2026-12-16—2026-12-23'),
        ('补采公开请求次数', state.get('requests_done')),
        ('补采后已见ID累计', state.get('seen_unique')),
        ('补采新增去重视频数', int(state.get('seen_unique')) - 12258),
        ('补采时间窗候选', 183),
        ('补采批次完整性', f'{len(nonempty)}个非空独立批次均通过行数与SHA-256核验；空批次不参与候选构建'),
        ('补采第一轮保留', '=COUNTIF(补采第一轮记录!E2:E184,"保留")'),
        ('补采第一轮剔除', '=COUNTIF(补采第一轮记录!E2:E184,"剔除")'),
        ('补采第二轮通过（含备选）', '=COUNTIF(补采第二轮记录!J2:J61,"通过*")'),
        ('补采第二轮剔除', '=COUNTIF(补采第二轮记录!J2:J61,"剔除")'),
        ('补采正式入选', '=COUNTIF(补采第二轮记录!J2:J61,"通过并入选")'),
        ('补采备选', '=COUNTIF(补采第二轮记录!J2:J61,"通过但未入选")'),
        ('最终人工保留', '=COUNTIF(正式样本!S2:S413,"保留")'),
        ('最终人工剔除', '=COUNTIF(正式样本!S2:S413,"剔除")'),
        ('最终待复核', '=COUNTIF(正式样本!S2:S413,"待复核")'),
        ('有效样本口径', '仅人工复核结果=保留；R332待复核不计入有效样本'),
        ('新增编号规则', 'R361—R412按通过筛选的N编号顺序追加，不重排原360条编号'),
    ]
    for label, value in additions:
        if label in existing:
            row = existing[label]
        else:
            row = stats.max_row + 1
            stats.cell(row, 1, label)
            set_body_style(stats.cell(row, 1), stats['A2'], wrap=True)
            stats.row_dimensions[row].height = 34
        stats.cell(row, 2, value)
        set_body_style(stats.cell(row, 2), stats['B2'], wrap=True)
    stats.auto_filter.ref = f'A1:B{stats.max_row}'

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'
    wb.active = wb.sheetnames.index('数据说明')
    wb.save(out_path)
    (WORK / '第二轮60条复核.json').write_text(json.dumps(second_output, ensure_ascii=False, indent=2), encoding='utf-8')
    with (WORK / '路线B_补采52条正式原始记录.jsonl').open('w', encoding='utf-8') as handle:
        for item in raw_output:
            handle.write(json.dumps(item, ensure_ascii=False) + '\n')

    counts = Counter(ws.cell(row, 19).value for row in range(2, 414))
    assert counts == Counter({'保留': 300, '剔除': 111, '待复核': 1})
    print('补采第一轮', Counter(x['first_result'] for x in first))
    print('补采第二轮', Counter(x['second_result'] for x in second_output))
    print('最终主表', counts, '总行数', ws.max_row - 1)
    print('新增正式编号', sample_ids[selected[0]['review_id']], '至', sample_ids[selected[-1]['review_id']])
    print('备选', sorted(backup_ids))
    print('输出', out_path)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--base', type=Path, default=DEFAULT_BASE)
    parser.add_argument('--out', type=Path, default=DEFAULT_OUT)
    args = parser.parse_args()
    main(args.base, args.out)
