from pathlib import Path
from copy import copy
import json
import math

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

WORK = Path(__file__).resolve().parent
OUT = WORK.parent / '路线B_防泄漏切分_三档对照与算法审计.xlsx'
NAVY = '173F5F'
BLUE = '0064E6'
GREY = '667085'
PALE = 'EAF2FF'
WHITE = 'FFFFFF'
BLACK = '17202A'
THIN = Side(style='thin', color='D9DEE5')


def setup(ws, widths):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.tabColor = BLUE
    for index, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(index)].width = width


def header(ws, row, labels):
    for col, label in enumerate(labels, 1):
        cell = ws.cell(row, col, label)
        cell.fill = PatternFill('solid', fgColor=NAVY)
        cell.font = Font(name='Microsoft YaHei', size=10, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = 34


def body(cell, wrap=False, center=False):
    cell.font = Font(name='Microsoft YaHei', size=10, color=BLACK)
    cell.alignment = Alignment(horizontal='center' if center else None, vertical='center' if center else 'top', wrap_text=wrap)
    cell.border = Border(bottom=THIN)


def write_table(ws, start_row, labels, rows, wraps=(), height=42):
    header(ws, start_row, labels)
    for r, values in enumerate(rows, start_row + 1):
        for c, value in enumerate(values, 1):
            ws.cell(r, c, value)
            body(ws.cell(r, c), c in wraps)
        ws.row_dimensions[r].height = height


def main():
    config = json.loads((WORK / '开发阶段/入选配置与开发摘要.json').read_text(encoding='utf-8'))
    lock = json.loads((WORK / '开发阶段/最终测试集锁.json').read_text(encoding='utf-8'))
    receipt = json.loads((WORK / '锁死测试结果/最终评估回执.json').read_text(encoding='utf-8'))
    metrics = pd.read_csv(WORK / '锁死测试结果/三档测试指标.csv')
    predictions = pd.read_csv(WORK / '锁死测试结果/三档测试集逐条预测.csv', dtype={'aweme_id': str})
    tuning = pd.read_csv(WORK / '开发阶段/验证集全部调参记录.csv')
    blind = pd.read_csv(WORK / '锁死测试结果/20条盲测错例归类.csv', dtype={'aweme_id': str})

    split_df = pd.read_csv(WORK / '开发阶段/时间切分.csv', dtype={'aweme_id': str})
    split_df['published_at'] = pd.to_datetime(split_df['published_at'])
    # 从最终主表读取全部有效样本；互动字段仅用于目标Y与评估区。
    from openpyxl import load_workbook
    source = load_workbook(WORK.parent / '路线B_同城真实生活UGC_补样后300条有效版.xlsx', data_only=True, read_only=True)
    ws = source['正式样本']
    records = []
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 19).value != '保留':
            continue
        records.append({
            'sample_id': ws.cell(r, 1).value, 'aweme_id': str(ws.cell(r, 2).value),
            'published_at': pd.Timestamp(ws.cell(r, 7).value), 'author_group': ws.cell(r, 6).value,
            'text': ws.cell(r, 4).value or '', 'topic': ws.cell(r, 21).value or ws.cell(r, 5).value,
            'duration': ws.cell(r, 10).value, 'digg_count': ws.cell(r, 11).value,
            'comment_count': ws.cell(r, 12).value, 'share_count': ws.cell(r, 13).value,
            'collect_count': ws.cell(r, 14).value, 'source_url': ws.cell(r, 16).value,
        })
    data = pd.DataFrame(records).merge(split_df[['sample_id', 'split']], on='sample_id', how='left')
    data = data.sort_values(['published_at', 'aweme_id']).reset_index(drop=True)
    data['publish_hour'] = data['published_at'].dt.hour
    data['publish_weekday'] = data['published_at'].dt.weekday.astype(str)
    data['text_length'] = data['text'].str.len()
    train_median = float(data[data['split'] == 'train']['text_length'].median())
    assert len(data) == 300 and train_median == 40

    wb = Workbook()
    intro = wb.active
    intro.title = '实验与锁库说明'
    intro.merge_cells('B2:I2')
    intro['B2'] = '路线B｜防泄漏切分、三档阶梯对照与轻量算法审计'
    intro['B2'].font = Font(name='Microsoft YaHei', size=18, bold=True, color=NAVY)
    intro.row_dimensions[2].height = 40
    notes = [
        ('数据文件', '路线B_同城真实生活UGC_补样后300条有效版.xlsx'),
        ('数据SHA-256', lock['data_sha256']),
        ('最终测试锁SHA-256', lock['test_lock_sha256']),
        ('有效样本', '=COUNTA(全部300条标签切分!A2:A301)'),
        ('切分规则', '按发布时间升序：180条训练、60条验证、60条最终测试；不按互动量排序。'),
        ('标签规则', '四项互动在训练集中的弱经验百分位等权平均，S≥0.70为高潜力；验证和测试只查训练参照。'),
        ('阈值规则', '仅看验证集：精确率≥0.60时最大化召回；若无方案达到，则最大化F1。最终测试不参与调参。'),
        ('最终测试使用', '核验数据与测试成员哈希后一次评估；测试结果未用于改特征、改提示词或重选阈值。'),
        ('随机种子', 20261230),
        ('精确率下限', 0.60),
        ('训练文本长度中位数', train_median),
    ]
    for row, (label, value) in enumerate(notes, 4):
        intro.cell(row, 2, label)
        body(intro.cell(row, 2), True)
        intro.merge_cells(start_row=row, start_column=3, end_row=row, end_column=9)
        intro.cell(row, 3, value)
        body(intro.cell(row, 3), True)
        intro.row_dimensions[row].height = 42
    split_rows = []
    for side, label in [('train', '训练'), ('validation', '验证'), ('test_locked', '最终测试')]:
        part = data[data['split'] == side]
        split_rows.append([label, len(part), part['published_at'].min().to_pydatetime(), part['published_at'].max().to_pydatetime(),
                           part['author_group'].nunique(), config['author_overlap'].get('development_test') if side == 'test_locked' else None])
    write_table(intro, 17, ['数据侧', '条数', '开始时间', '结束时间', '作者数', '与开发侧作者重叠'], split_rows, height=38)
    for row in range(18, 21):
        intro.cell(row, 3).number_format = 'yyyy-mm-dd hh:mm'
        intro.cell(row, 4).number_format = 'yyyy-mm-dd hh:mm'
    intro['F18'] = '—'
    intro['F19'] = config['author_overlap']['train_validation']
    intro['F20'] = config['author_overlap']['development_test']
    selected_rows = []
    for name in ['最笨基线', '仅上下文基线', '上下文与文本结合']:
        item = config['selected'][name]
        val = item['validation']
        setting = item.get('rule') or f"C={item['C']}；class_weight={item['class_weight']}"
        selected_rows.append([name, setting, item['threshold'], val['TP'], val['FP'], val['TN'], val['FN'], val['precision'], val['recall'], val['macro_f1']])
    write_table(intro, 23, ['模型', '入选配置', '验证阈值', 'TP', 'FP', 'TN', 'FN', '验证Precision', '验证Recall', '验证Macro-F1'], selected_rows, wraps=(2,), height=46)
    for row in range(24, 27):
        for col in (8, 9, 10): intro.cell(row, col).number_format = '0.0000'
    intro.merge_cells('B29:I29')
    intro['B29'] = '输入边界：时长、发布小时、星期、题材为上下文；文本模型另加入字符2—4gram TF-IDF。未使用账号历史互动，因为互动指标只允许生成Y；作者ID、视频ID和链接均不进入X。'
    body(intro['B29'], True)
    intro.row_dimensions[29].height = 54
    intro.merge_cells('B31:I31')
    intro['B31'] = '岗位代价：误报会占用编辑审核与推荐位，漏报会错过潜力选题。阈值只体现本次初筛偏好，不代表高互动等于优质、安全或应推荐。'
    body(intro['B31'], True)
    intro.row_dimensions[31].height = 46
    setup(intro, [3, 22, 26, 24, 20, 16, 14, 16, 16, 18])

    all_ws = wb.create_sheet('全部300条标签切分')
    all_headers = ['样本编号', '视频ID', '发布时间', '数据侧', '作者分组ID', '内容_清洗', '题材', '时长秒', '发布小时', '星期',
                   '点赞', '评论', '转发', '收藏', '点赞训练百分位', '评论训练百分位', '转发训练百分位', '收藏训练百分位', '综合S', '高潜力Y', 'Source URL']
    header(all_ws, 1, all_headers)
    side_cn = {'train': '训练', 'validation': '验证', 'test_locked': '最终测试'}
    for i, item in data.iterrows():
        r = i + 2
        values = [item.sample_id, item.aweme_id, item.published_at.to_pydatetime(), side_cn[item.split], item.author_group,
                  item.text, item.topic, item.duration, item.publish_hour, item.publish_weekday,
                  item.digg_count, item.comment_count, item.share_count, item.collect_count]
        for c, value in enumerate(values, 1):
            all_ws.cell(r, c, value)
        for offset, source_col in enumerate(('K', 'L', 'M', 'N'), 15):
            all_ws.cell(r, offset, f'=COUNTIF(${source_col}$2:${source_col}$181,"<="&{source_col}{r})/180')
        all_ws.cell(r, 19, f'=AVERAGE(O{r}:R{r})')
        all_ws.cell(r, 20, f'=IF(S{r}>=0.7,1,0)')
        all_ws.cell(r, 21, item.source_url)
        for c in range(1, 22): body(all_ws.cell(r, c), c in (6, 21))
        all_ws.cell(r, 3).number_format = 'yyyy-mm-dd hh:mm'
        for c in range(15, 20): all_ws.cell(r, c).number_format = '0.000000'
        all_ws.row_dimensions[r].height = 42
    all_ws.freeze_panes = 'F2'
    all_ws.auto_filter.ref = 'A1:U301'
    all_ws['O1'].comment = Comment('每一侧都只用K2:N181的训练集互动作为经验参照，禁止在验证／测试上重新计算百分位。', 'Kimi')
    setup(all_ws, [12, 22, 20, 14, 18, 60, 20, 12, 12, 10, 14, 14, 14, 14, 18, 18, 18, 18, 14, 14, 50])

    pred_ws = wb.create_sheet('测试集逐条预测')
    pred_headers = ['样本编号', '模型', '发布时间', '题材', '内容_清洗', '时长秒', '发布小时', '文本字数', '题材审计组', '长度审计组',
                    '实际Y', '模型分数', '锁定阈值', '预测Y', '结果', '综合S', 'Source URL', '视频ID']
    header(pred_ws, 1, pred_headers)
    model_order = {'最笨基线': 0, '仅上下文基线': 1, '上下文与文本结合': 2}
    predictions = predictions.sort_values(['model', 'published_at', 'aweme_id'], key=lambda s: s.map(model_order) if s.name == 'model' else s).reset_index(drop=True)
    for i, item in predictions.iterrows():
        r = i + 2
        values = [item.sample_id, item.model, pd.Timestamp(item.published_at).to_pydatetime(), item.topic, item.text,
                  item.duration, item.publish_hour, len(str(item.text))]
        for c, value in enumerate(values, 1): pred_ws.cell(r, c, value)
        pred_ws.cell(r, 9, f'=IF(OR(D{r}="乡村与三农",D{r}="方言与地域文化",D{r}="校园青年"),"地域文化／乡村／校园","其他题材")')
        pred_ws.cell(r, 10, f'=IF(H{r}<=\'实验与锁库说明\'!$C$14,"短文案（≤训练中位数40字）","长文案（＞训练中位数40字）")')
        pred_ws.cell(r, 11, f'=INDEX(全部300条标签切分!$T$2:$T$301,MATCH(A{r},全部300条标签切分!$A$2:$A$301,0))')
        pred_ws.cell(r, 12, float(item.score))
        threshold = metrics.loc[metrics['model'] == item.model, 'threshold'].iloc[0]
        pred_ws.cell(r, 13, float(threshold))
        pred_ws.cell(r, 14, f'=IF(L{r}>=M{r},1,0)')
        pred_ws.cell(r, 15, f'=IF(AND(N{r}=1,K{r}=0),"误报FP",IF(AND(N{r}=0,K{r}=1),"漏报FN","正确"))')
        pred_ws.cell(r, 16, float(item.score_S))
        pred_ws.cell(r, 17, item.source_url)
        pred_ws.cell(r, 18, item.aweme_id)
        for c in range(1, 19): body(pred_ws.cell(r, c), c in (5, 17))
        pred_ws.cell(r, 3).number_format = 'yyyy-mm-dd hh:mm'
        for c in (12, 13, 16): pred_ws.cell(r, c).number_format = '0.000000'
        pred_ws.row_dimensions[r].height = 46
    pred_ws.freeze_panes = 'E2'
    pred_ws.auto_filter.ref = 'A1:R181'
    for value, fill, color in [('误报FP', 'FDECEA', 'B42318'), ('漏报FN', 'FFF6DC', '8A6100'), ('正确', 'E8F5E9', '237804')]:
        pred_ws.conditional_formatting.add('O2:O181', FormulaRule(formula=[f'$O2="{value}"'], fill=PatternFill('solid', fgColor=fill), font=Font(color=color)))
    setup(pred_ws, [12, 22, 20, 20, 58, 12, 12, 12, 24, 28, 12, 14, 14, 12, 14, 14, 48, 22])

    metric_ws = wb.create_sheet('三档测试对照')
    metric_headers = ['模型', '阈值', 'TP', 'FP', 'TN', 'FN', 'Precision', 'Recall', 'F1正类', 'F1负类', 'Macro-F1', 'PR-AUC', 'ROC-AUC', 'Precision@10', 'Precision@20', 'Precision分子分母', 'Recall分子分母']
    header(metric_ws, 1, metric_headers)
    for i, name in enumerate(['最笨基线', '仅上下文基线', '上下文与文本结合'], 2):
        metric_ws.cell(i, 1, name)
        source = metrics[metrics['model'] == name].iloc[0]
        metric_ws.cell(i, 2, float(source.threshold))
        definitions = [(3, 1, 1), (4, 0, 1), (5, 0, 0), (6, 1, 0)]
        for col, actual, pred in definitions:
            metric_ws.cell(i, col, f'=COUNTIFS(测试集逐条预测!$B$2:$B$181,$A{i},测试集逐条预测!$K$2:$K$181,{actual},测试集逐条预测!$N$2:$N$181,{pred})')
        metric_ws.cell(i, 7, f'=IF(C{i}+D{i}=0,0,C{i}/(C{i}+D{i}))')
        metric_ws.cell(i, 8, f'=IF(C{i}+F{i}=0,0,C{i}/(C{i}+F{i}))')
        metric_ws.cell(i, 9, f'=IF(2*C{i}+D{i}+F{i}=0,0,2*C{i}/(2*C{i}+D{i}+F{i}))')
        metric_ws.cell(i, 10, f'=IF(2*E{i}+D{i}+F{i}=0,0,2*E{i}/(2*E{i}+D{i}+F{i}))')
        metric_ws.cell(i, 11, f'=AVERAGE(I{i}:J{i})')
        for col, key in [(12, 'pr_auc'), (13, 'roc_auc'), (14, 'precision_at_10'), (15, 'precision_at_20')]:
            metric_ws.cell(i, col, float(source[key]))
        metric_ws.cell(i, 16, f'=IF(C{i}+D{i}=0,"0/0（按0报告）",C{i}&"/"&(C{i}+D{i}))')
        metric_ws.cell(i, 17, f'=C{i}&"/"&(C{i}+F{i})')
        for c in range(1, 18): body(metric_ws.cell(i, c), c == 1)
        for c in range(7, 16): metric_ws.cell(i, c).number_format = '0.0000'
        metric_ws.row_dimensions[i].height = 44
    metric_ws['A7'] = '真实变化（文本结合－对照）'
    metric_ws['A7'].font = Font(name='Microsoft YaHei', bold=True, color=NAVY)
    delta_rows = [('较最笨基线', 2), ('较仅上下文基线', 3)]
    for r, (label, base_row) in enumerate(delta_rows, 8):
        metric_ws.cell(r, 1, label)
        for col in (7, 8, 9, 10, 11, 12, 13, 14, 15):
            letter = get_column_letter(col)
            metric_ws.cell(r, col, f'={letter}4-{letter}{base_row}')
            metric_ws.cell(r, col).number_format = '+0.0000;-0.0000;0.0000'
        for c in range(1, 18): body(metric_ws.cell(r, c), True)
    metric_ws.merge_cells('A12:Q12')
    metric_ws['A12'] = '解读：文本结合的Macro-F1提升不等于各方面都更好。其召回率仍低，Precision只有2／4；多数类基线Precision为0／0，按0报告。PR-AUC、ROC-AUC与Precision@K由锁定的预测分数计算，未参与阈值选择。'
    body(metric_ws['A12'], True)
    metric_ws.row_dimensions[12].height = 54
    metric_ws.freeze_panes = 'C2'
    setup(metric_ws, [26, 12, 10, 10, 10, 10, 14, 14, 14, 14, 14, 14, 14, 16, 16, 22, 20])

    tuning_ws = wb.create_sheet('验证集调参记录')
    tuning_headers = ['模型', 'C', 'class_weight', '阈值', 'TP', 'FP', 'TN', 'FN', 'Precision', 'Recall', 'F1正类', 'Macro-F1', '达到精确率下限']
    header(tuning_ws, 1, tuning_headers)
    for i, item in tuning.iterrows():
        r = i + 2
        values = [item['model'], item['C'], item['class_weight'], item['threshold'], item['TP'], item['FP'], item['TN'], item['FN']]
        for c, value in enumerate(values, 1): tuning_ws.cell(r, c, value)
        tuning_ws.cell(r, 9, f'=IF(E{r}+F{r}=0,0,E{r}/(E{r}+F{r}))')
        tuning_ws.cell(r, 10, f'=IF(E{r}+H{r}=0,0,E{r}/(E{r}+H{r}))')
        tuning_ws.cell(r, 11, f'=IF(2*E{r}+F{r}+H{r}=0,0,2*E{r}/(2*E{r}+F{r}+H{r}))')
        tuning_ws.cell(r, 12, f'=AVERAGE(K{r},IF(2*G{r}+F{r}+H{r}=0,0,2*G{r}/(2*G{r}+F{r}+H{r})))')
        tuning_ws.cell(r, 13, f'=IF(AND(I{r}>=\'实验与锁库说明\'!$C$13,E{r}+F{r}>0),"是","否")')
        for c in range(1, 14): body(tuning_ws.cell(r, c))
        for c in range(9, 13): tuning_ws.cell(r, c).number_format = '0.000000'
    tuning_ws.freeze_panes = 'A2'
    tuning_ws.auto_filter.ref = f'A1:M{len(tuning)+1}'
    setup(tuning_ws, [24, 10, 16, 12, 10, 10, 10, 10, 14, 14, 14, 14, 20])

    audit_ws = wb.create_sheet('分组误差审计')
    audit_headers = ['审计维度', '子群体', '样本数', '实际正类', '实际负类', 'TP', 'FP', 'TN', 'FN', '误报率FPR', '漏报率FNR', 'FPR分子分母', 'FNR分子分母']
    header(audit_ws, 1, audit_headers)
    audit_rows = [('题材群体', '其他题材', 'I'), ('题材群体', '地域文化／乡村／校园', 'I'),
                  ('表达长度', '短文案（≤训练中位数40字）', 'J'), ('表达长度', '长文案（＞训练中位数40字）', 'J')]
    for r, (dimension, group, group_col) in enumerate(audit_rows, 2):
        audit_ws.cell(r, 1, dimension)
        audit_ws.cell(r, 2, group)
        common = f'测试集逐条预测!$B$2:$B$181,"上下文与文本结合",测试集逐条预测!${group_col}$2:${group_col}$181,$B{r}'
        audit_ws.cell(r, 3, f'=COUNTIFS({common})')
        audit_ws.cell(r, 4, f'=COUNTIFS({common},测试集逐条预测!$K$2:$K$181,1)')
        audit_ws.cell(r, 5, f'=COUNTIFS({common},测试集逐条预测!$K$2:$K$181,0)')
        for col, actual, pred in [(6, 1, 1), (7, 0, 1), (8, 0, 0), (9, 1, 0)]:
            audit_ws.cell(r, col, f'=COUNTIFS({common},测试集逐条预测!$K$2:$K$181,{actual},测试集逐条预测!$N$2:$N$181,{pred})')
        audit_ws.cell(r, 10, f'=IF(G{r}+H{r}=0,0,G{r}/(G{r}+H{r}))')
        audit_ws.cell(r, 11, f'=IF(F{r}+I{r}=0,0,I{r}/(F{r}+I{r}))')
        audit_ws.cell(r, 12, f'=G{r}&"/"&(G{r}+H{r})')
        audit_ws.cell(r, 13, f'=I{r}&"/"&(F{r}+I{r})')
        for c in range(1, 14): body(audit_ws.cell(r, c), c == 2)
        for c in (10, 11): audit_ws.cell(r, c).number_format = '0.00%'
        audit_ws.row_dimensions[r].height = 44
    audit_ws.merge_cells('A8:M8')
    audit_ws['A8'] = '审计对象仅为上下文与文本结合模型的60条最终测试。地域文化／乡村／校园组FNR=7／7，长文案组FNR=10／10，是需要优先人工补审的偏差信号；子群体很小，不作全平台推断。'
    body(audit_ws['A8'], True)
    audit_ws.row_dimensions[8].height = 54
    setup(audit_ws, [18, 34, 12, 14, 14, 10, 10, 10, 10, 16, 16, 20, 20])

    blind_ws = wb.create_sheet('20条盲测错例')
    blind_headers = ['盲测编号', '样本编号', '错误类型', '模型分数', '内容_清洗', '题材', '错因主类', '盲化复核说明', '编辑处理底线', 'Source URL']
    header(blind_ws, 1, blind_headers)
    for i, item in blind.iterrows():
        r = i + 2
        values = [item.blind_id, item.sample_id, item.error_type, item.score, item.text, item.topic,
                  item['错因主类'], item['盲化复核说明'], item['编辑处理底线'], item.source_url]
        for c, value in enumerate(values, 1):
            blind_ws.cell(r, c, value)
            body(blind_ws.cell(r, c), c in (5, 7, 8, 9, 10))
        blind_ws.cell(r, 4).number_format = '0.000000'
        blind_ws.row_dimensions[r].height = 78
    blind_ws.freeze_panes = 'E2'
    blind_ws.auto_filter.ref = 'A1:J21'
    blind_ws['A1'].comment = Comment('先隐去互动量、S、真实Y、预测Y和模型分数进行文本复核，再解除映射。20条由全部2条FP与固定种子抽取的18条FN组成。', 'Kimi')
    setup(blind_ws, [12, 12, 14, 14, 58, 20, 26, 64, 60, 48])

    boundary_ws = wb.create_sheet('边界与人工底线')
    boundary_rows = [
        ('平台采样偏差', '同城feed不是全平台概率抽样；只覆盖两个采集日与可公开访问内容，不能外推全抖音。'),
        ('观察窗与曝光', '7—14天观察窗仍有曝光时长差异；未获得播放量、推荐来源、流量扶持和投放数据。'),
        ('未采到的混杂因素', '画面、音频、人物表现、剪辑节奏、账号粉丝关系、发布时间竞争、节日天气、地域事件、商业投放均未完整进入模型。'),
        ('目标边界', '高互动不等于优质、利他、安全或社区价值；S是训练分布内的相对互动标签，不是因果结论。'),
        ('特征边界', '文本和少量上下文无法核验事实、原创性、营销属性、专业正确性或实际视听质量。'),
        ('切分与漂移', '严格按时间切分，开发侧与最终测试作者重叠为0；近期分布变化可能使验证阈值失效。'),
        ('小样本不确定性', '最终测试60条；文本结合只预测4条正类，Precision=2／4，子群体审计也只有7—46条，不能夸大稳定性。'),
        ('不得自动放行', '健康声明、突发事故、专业高风险操作、未成年人、隐私、灾难悲剧、动物风险行为必须人工审核。'),
        ('营销与版权', '本地商家推广、软性广告、影视IP、搬运混剪、音乐及素材版权必须由编辑核验。'),
        ('文化与地域', '方言、乡村、校园和民族地域内容不能因模型低分被自动压掉，应设人工补审与申诉入口。'),
        ('当前使用建议', '只能作为课程实验和后续改进基线，不应直接上线自动筛题；更不能根据本次测试成绩重调阈值后再报同一测试。'),
        ('下一步合理改进', '在全新时间批次上复验；扩大样本并预先登记分组审计，增加经授权的视听特征时仍须保持时间隔离。'),
    ]
    write_table(boundary_ws, 1, ['边界／底线', '具体说明'], boundary_rows, wraps=(1, 2), height=58)
    setup(boundary_ws, [28, 120])

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'
    wb.active = 0
    wb.save(OUT)
    print(OUT)


if __name__ == '__main__':
    main()
