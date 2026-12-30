#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""路线B｜高潜力初筛分类器（单文件，可独立运行）

它做什么
  输入一条抖音视频在「发布前」就能知道的四类信息——
    文案（含话题）、时长（秒）、发布小时、题材子类（星期可选）
  输出 0—1 的分数与「是否进入高潜力候选」。

它不是什么
  ✗ 不是「爆款概率」。Y = 训练集参照下四项互动（赞/评/转/藏）的弱经验分布等权均值 S>=0.70，
    也就是「这条视频在同批样本里排在前面 30%」。
  ✗ 不能输入互动量。点赞/评论/转发/收藏只用于当年造标签，绝不进模型。
  ✗ 在锁死测试集上很弱：Precision 0.500(2/4)，Recall 0.087(2/23)，F1正 0.148，
    Macro-F1 0.450，PR-AUC 0.459 —— 全判负的 Macro-F1 也有 0.381。只当「排序/初筛」用。

训练范围（三档，默认全量 300 版）
  --fit train      180 条（审计版：与报告里「上下文与文本结合」逐位一致，可被 --verify 核对）
  --fit trainval   240 条（训练+验证；测试集未参与，但不能再用报告的测试指标）
  --fit all        300 条（全量交付版，**默认**；测试集 60 条已进训练，不得再引用任何测试分数）

用法
  python3 classifier.py --fit all
  python3 classifier.py --predict "冬至夜最长，唱戏暖心房 #冬至" --duration 56 --hour 19 --topic 方言与地域文化
  python3 classifier.py --batch 新视频.csv        # 列：text,duration,publish_hour,[weekday],[topic]
  python3 classifier.py --verify                  # 180 审计版与归档测试预测逐条对分（应全 0 误差）
  python3 classifier.py --list-topics
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import joblib
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from scipy.sparse import hstack
from sklearn.compose import ColumnTransformer
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.impute import SimpleImputer
from sklearn.linear_model import LogisticRegression
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler

HERE = Path(__file__).resolve().parent
SEED = 20261230
METRICS = ['digg_count', 'comment_count', 'share_count', 'collect_count']
THRESHOLD = 0.65          # 验证集选出的阈值（见 开发阶段/入选配置与开发摘要.json）
C_REG = 1.0               # 验证集选出的 C
CLASS_WEIGHT = 'balanced'
DEFAULT_MODEL = HERE / '模型_all300.joblib'   # 默认：全量 300 版（2026-12-30 晚本人选择）
AUDIT_MODEL = HERE / '模型_train180.joblib'   # 审计版：与 MODEL_CARD.md 的报告逐位一致
MODEL_FILES = {'train': '模型_train180.joblib', 'trainval': '模型_trainval.joblib',
               'all': '模型_all300.joblib'}


def resolve_model() -> Path:
    """默认优先全量版；没有就退回审计版（便于 --fit train 后直接 --verify 场景）。"""
    return DEFAULT_MODEL if DEFAULT_MODEL.exists() else AUDIT_MODEL

# 数据与归档结果：兼容「最终提交包」与「提交补件」两种摆放
SEARCH_DIRS = [
    HERE,
    HERE.parent,
    HERE.parent / '路线B_建模审计工作',
    HERE.parent / '路线B_防泄漏建模与审计复现包' / '路线B_建模审计工作',
    HERE.parent.parent / '路线B｜防泄漏建模与审计复现包' / '路线B_建模审计工作',
    HERE.parent.parent / '路线B｜防泄漏建模与审计复现包',
    HERE.parent.parent / '路线B_建模审计工作',
    HERE.parent.parent,
]
DATA_NAME = '路线B_同城真实生活UGC_补样后300条有效版.xlsx'
SPLIT_NAME = '时间切分.csv'
ARCHIVE_PRED_NAME = '三档测试集逐条预测.csv'


def find_file(name: str) -> Path | None:
    for d in SEARCH_DIRS:
        for p in (d / name, d / '开发阶段' / name, d / '锁死测试结果' / name):
            if p.exists():
                return p
    return None


def load_data(path: Path | None = None) -> pd.DataFrame:
    """与 model_pipeline.load_data 同一口径：只取「保留」的 300 条有效样本。"""
    path = path or find_file(DATA_NAME)
    if path is None:
        raise SystemExit('找不到数据文件 ' + DATA_NAME + '，请把它放到本脚本同级目录。')
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb['正式样本']
    rows = []
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 19).value != '保留':
            continue
        rows.append({
            'sample_id': ws.cell(r, 1).value,
            'aweme_id': str(ws.cell(r, 2).value),
            'text': ws.cell(r, 4).value or '',
            'topic_auto': ws.cell(r, 5).value,
            'published_at': pd.Timestamp(ws.cell(r, 7).value),
            'duration': float(ws.cell(r, 10).value) if ws.cell(r, 10).value is not None else np.nan,
            'digg_count': int(ws.cell(r, 11).value),
            'comment_count': int(ws.cell(r, 12).value),
            'share_count': int(ws.cell(r, 13).value),
            'collect_count': int(ws.cell(r, 14).value),
            'topic': ws.cell(r, 21).value or ws.cell(r, 5).value,
        })
    df = pd.DataFrame(rows)
    assert len(df) == 300, len(df)
    df = df.sort_values(['published_at', 'aweme_id'], ascending=True).reset_index(drop=True)
    df['publish_hour'] = df['published_at'].dt.hour.astype(int)
    df['publish_weekday'] = df['published_at'].dt.weekday.astype(str)
    df['duration_log'] = np.log1p(df['duration'].clip(lower=0))
    return df


def add_split(df: pd.DataFrame) -> pd.DataFrame:
    """读冻结的时间切分（180/60/60）；没有就用同一规则现算。"""
    sp = find_file(SPLIT_NAME)
    if sp is not None:
        m = pd.read_csv(sp, dtype={'aweme_id': str}).set_index('sample_id')['split'].to_dict()
        df = df.copy()
        df['split'] = df['sample_id'].map(m)
    else:
        df = df.copy()
        df['split'] = ['train'] * 180 + ['validation'] * 60 + ['test_locked'] * 60
    return df


def add_labels(df: pd.DataFrame, reference: pd.DataFrame) -> pd.DataFrame:
    """标签只用于训练；参照永远是训练集。"""
    out = df.copy()
    for m in METRICS:
        ref = np.sort(reference[m].to_numpy(dtype=float))
        out[f'{m}_pct'] = np.searchsorted(ref, out[m].to_numpy(dtype=float), side='right') / len(ref)
    out['score_S'] = out[[f'{m}_pct' for m in METRICS]].mean(axis=1)
    out['high_potential'] = (out['score_S'] >= 0.70).astype(int)
    return out


def context_preprocessor() -> ColumnTransformer:
    numeric = Pipeline([('impute', SimpleImputer(strategy='median')), ('scale', StandardScaler())])
    categorical = Pipeline([
        ('impute', SimpleImputer(strategy='most_frequent')),
        ('onehot', OneHotEncoder(handle_unknown='ignore')),
    ])
    return ColumnTransformer([
        ('numeric', numeric, ['duration_log', 'publish_hour']),
        ('categorical', categorical, ['publish_weekday', 'topic']),
    ])


def vectorizer() -> TfidfVectorizer:
    return TfidfVectorizer(analyzer='char', ngram_range=(2, 4), min_df=2, max_df=0.95,
                           max_features=20000, sublinear_tf=True, dtype=np.float64)


def fit(scope: str = 'train', verbose: bool = True) -> dict:
    """scope: train(180) / trainval(240) / all(300)。配置冻结，不再调参。"""
    df = add_split(load_data())
    ref = df[df['split'] == 'train']
    if scope == 'train':
        fit_df = df[df['split'] == 'train']
    elif scope == 'trainval':
        fit_df = df[df['split'].isin(['train', 'validation'])]
    elif scope == 'all':
        fit_df = df
    else:
        raise SystemExit('scope 只能是 train / trainval / all')
    fit_df = add_labels(fit_df, ref)
    ctx = context_preprocessor()
    x_ctx = ctx.fit_transform(fit_df)
    vec = vectorizer()
    x_txt = vec.fit_transform(fit_df['text'])
    clf = LogisticRegression(C=C_REG, class_weight=CLASS_WEIGHT, max_iter=4000, random_state=SEED)
    clf.fit(hstack([x_txt, x_ctx], format='csr'), fit_df['high_potential'])
    bundle = {
        'context': ctx, 'vectorizer': vec, 'classifier': clf,
        'threshold': THRESHOLD, 'scope': scope, 'n_fit': int(len(fit_df)),
        'pos_fit': int(fit_df['high_potential'].sum()),
        'C': C_REG, 'class_weight': CLASS_WEIGHT, 'seed': SEED,
        'label_rule': 'S=四项互动在训练集上的弱经验分布(<=x比例)等权均值；S>=0.70 为高潜力',
        'target_note': 'Y=发布后7—14天内相对同批样本的前30%；不是绝对爆款',
    }
    if verbose:
        print(f'[fit] scope={scope} n={len(fit_df)} 正类={bundle["pos_fit"]} '
              f'C={C_REG} class_weight={CLASS_WEIGHT} 词表={len(vec.vocabulary_)} 阈值={THRESHOLD}')
        flag = (predict_frame(bundle, df)['score'] >= THRESHOLD).sum()
        print(f'[fit] 把训练好的模型回放全部 300 条：判为高潜力候选 {int(flag)} 条')
        if scope == 'all':
            print('[警告] 本模型用到了测试集标签；此后任何文档都不许再引用测试集成绩。')
    return bundle


def _frame(df: pd.DataFrame) -> pd.DataFrame:
    out = pd.DataFrame({
        'text': df['text'].astype(str).fillna('').to_numpy(),
        'duration_log': np.log1p(np.clip(df['duration'].to_numpy(dtype=float), 0, None)),
        'publish_hour': df['publish_hour'].to_numpy(dtype=float),
    })
    wd = df['publish_weekday'] if 'publish_weekday' in df.columns else pd.Series([np.nan] * len(df))
    out['publish_weekday'] = wd.astype(str).where(wd.notna(), np.nan).to_numpy()
    out['topic'] = (df['topic'] if 'topic' in df.columns else pd.Series([np.nan] * len(df))).to_numpy()
    return out


def predict_frame(bundle: dict, df: pd.DataFrame) -> pd.DataFrame:
    frame = _frame(df)
    x_ctx = bundle['context'].transform(frame)
    x = hstack([bundle['vectorizer'].transform(frame['text']), x_ctx], format='csr')
    score = bundle['classifier'].predict_proba(x)[:, 1]
    pred = (score >= bundle['threshold']).astype(int)
    return pd.DataFrame({'score': score, 'label': pred})


def explain(bundle: dict, one: dict, k: int = 8) -> str:
    """单条解释：分数 = sigmoid(截距 + 文本·权重 + 上下文·权重)。"""
    frame = _frame(pd.DataFrame([one]))
    x_ctx = bundle['context'].transform(frame)
    vec = bundle['vectorizer']
    x_txt = vec.transform(frame['text'])
    clf = bundle['classifier']
    coef = clf.coef_[0]
    n_txt = x_txt.shape[1]
    txt_part = x_txt.toarray()[0] * coef[:n_txt]
    ctx_part = x_ctx.toarray()[0] * coef[n_txt:]
    names = vec.get_feature_names_out()
    ctx_names = bundle['context'].get_feature_names_out()
    items = [(names[i], txt_part[i]) for i in np.nonzero(txt_part)[0]]
    items += [(str(ctx_names[i]), ctx_part[i]) for i in np.nonzero(ctx_part)[0]]
    items.sort(key=lambda t: -t[1])
    pos = [f'{n}({v:+.2f})' for n, v in items if v > 0][:k]
    neg = [f'{n}({v:+.2f})' for n, v in items if v < 0][:k]
    z = clf.intercept_[0] + txt_part.sum() + ctx_part.sum()
    lines = [f'  截距 {clf.intercept_[0]:+.3f}　文本块 {txt_part.sum():+.3f}　上下文块 {ctx_part.sum():+.3f}　'
             f'加权和 {z:+.3f} → σ={1 / (1 + np.exp(-z)):.3f}']
    lines.append('  加分项：' + ('、'.join(pos) if pos else '（无）'))
    lines.append('  减分项：' + ('、'.join(neg) if neg else '（无）'))
    lines.append('  注：正类权重只认训练集里的字词／时段／时长／题材统计，不代表因果。')
    return '\n'.join(lines)


def _banner(bundle: dict) -> str:
    head = ('【模型卡摘要】高潜力=四项互动相对训练集参照的前30%（非绝对爆款）。'
            f'训练：scope={bundle["scope"]} n={bundle["n_fit"]} 正类={bundle["pos_fit"]}；')
    if bundle.get('scope') == 'all':
        return (head + '【全量 300 版：测试集 60 条已进训练，本模型的任何测试分数一律作废、不得引用。'
                '可引用的测试成绩只属于 180 条审计版：P=0.500(2/4) R=0.087(2/23) F1正=0.148 Macro-F1=0.450 PR-AUC=0.459。】'
                '分数不是概率，只用来排优先级；判为 0 不等于不会火。')
    return (head + '锁死测试集(z=180训练版)：P=0.500(2/4) R=0.087(2/23) F1正=0.148 Macro-F1=0.450 PR-AUC=0.459。'
            '分数不是概率，只用来排优先级；判为 0 不等于不会火。')


def predict_one(bundle: dict, text: str, duration: float, hour: int,
                weekday: int | None = None, topic: str | None = None,
                show_explain: bool = True) -> dict:
    one = {'text': text, 'duration': duration, 'publish_hour': hour}
    if weekday is not None:
        one['publish_weekday'] = str(int(weekday))
    if topic:
        one['topic'] = topic
    res = predict_frame(bundle, pd.DataFrame([one])).iloc[0]
    label_txt = '高潜力候选（进入人工复核）' if res['label'] == 1 else '不优先（本轮不进复核）'
    print(f'分数 {res["score"]:.3f} ｜ 阈值 {bundle["threshold"]}  →  {label_txt}')
    if show_explain:
        print(explain(bundle, one))
    return {'score': float(res['score']), 'label': int(res['label'])}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description='路线B 高潜力初筛分类器（文案+上下文 → 0/1）')
    ap.add_argument('--fit', choices=['train', 'trainval', 'all'], help='训练并保存模型')
    ap.add_argument('--predict', help='一条视频的文案（含话题）')
    ap.add_argument('--duration', type=float, help='时长（秒）')
    ap.add_argument('--hour', type=int, help='发布小时 0-23')
    ap.add_argument('--weekday', type=int, help='星期 0=周一…6=周日（可省，省了按训练集众数）')
    ap.add_argument('--topic', help='题材子类（--list-topics 查看；可省）')
    ap.add_argument('--batch', help='批量预测 CSV：text,duration,publish_hour,[weekday],[topic]')
    ap.add_argument('--out', help='批量结果另存 CSV')
    ap.add_argument('--verify', action='store_true', help='与归档测试预测逐条核对分数')
    ap.add_argument('--list-topics', action='store_true')
    ap.add_argument('--model', default=None,
                    help='模型文件；默认用 模型_all300.joblib（全量版），没有就退回 模型_train180.joblib（审计版）')
    ap.add_argument('--no-explain', action='store_true')
    args = ap.parse_args(argv)

    if args.list_topics:
        df = load_data()
        print('题材子类（人工）：')
        for t, n in df['topic'].fillna('（空）').value_counts().items():
            print(f'  {t}  {n}')
        return 0

    if args.fit:
        bundle = fit(args.fit)
        out = HERE / MODEL_FILES[args.fit]
        joblib.dump(bundle, out)
        print('[fit] 已保存', out.name)
        return 0

    if args.verify:
        bundle = fit('train', verbose=False)
        arch = find_file(ARCHIVE_PRED_NAME)
        if arch is None:
            print('找不到归档预测 三档测试集逐条预测.csv，跳过核对。')
            return 1
        pred = pd.read_csv(arch, dtype={'aweme_id': str})
        pred = pred[pred['model'] == '上下文与文本结合']
        df = load_data().set_index('sample_id')
        now = predict_frame(bundle, df.loc[pred['sample_id']].reset_index())
        diff = np.abs(now['score'].to_numpy() - pred['score'].to_numpy()).max()
        same = (now['label'].to_numpy() == pred['prediction'].to_numpy()).all()
        print(f'[verify] 对照 {len(pred)} 条测试样本：最大分数差 {diff:.2e}；判定全一致：{bool(same)}')
        print('[verify] ' + ('通过：本脚本训练出的模型与报告里的模型是同一个。' if diff < 1e-9 and same else '不通过！'))
        return 0 if diff < 1e-9 and same else 1

    if args.predict:
        model_path = Path(args.model) if args.model else resolve_model()
        if not model_path.exists():
            print('还没有模型文件，先跑：python3 classifier.py --fit all'); return 1
        if args.duration is None or args.hour is None:
            print('--predict 需要同时给 --duration 与 --hour'); return 1
        bundle = joblib.load(model_path)
        print(_banner(bundle))
        predict_one(bundle, args.predict, args.duration, args.hour, args.weekday, args.topic,
                    show_explain=not args.no_explain)
        return 0

    if args.batch:
        model_path = Path(args.model) if args.model else resolve_model()
        bundle = joblib.load(model_path)
        df = pd.read_csv(args.batch)
        need = {'text', 'duration', 'publish_hour'}
        if not need.issubset(df.columns):
            raise SystemExit('CSV 至少要有列：text,duration,publish_hour（weekday/topic 可省）')
        res = predict_frame(bundle, df)
        df['score'] = res['score'].round(4)
        df['label'] = res['label']
        df = df.sort_values('score', ascending=False)
        out = Path(args.out) if args.out else Path(args.batch).with_name('批量预测结果.csv')
        df.to_csv(out, index=False, encoding='utf-8-sig')
        print(_banner(bundle))
        print(f'[batch] {len(df)} 条 → 判高潜力 {int(df["label"].sum())} 条；结果写到 {out.name}')
        print(df.head(15).to_string(index=False))
        return 0

    ap.print_help()
    return 0


if __name__ == '__main__':
    sys.exit(main())
