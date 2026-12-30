#!/usr/bin/env python3
"""路线B：时间切分、训练集参照标签、三档对照与锁死测试评估。

运行顺序：
1. python3 model_pipeline.py develop
2. python3 model_pipeline.py evaluate

develop只使用训练集和验证集拟合、调参与选择阈值；evaluate核验测试集锁，
然后进行一次最终测试。若测试结果已存在，默认拒绝重复评估。
"""
from pathlib import Path
from datetime import datetime
from collections import Counter
import argparse
import hashlib
import json
import math

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from scipy.sparse import hstack
from sklearn.compose import ColumnTransformer
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.impute import SimpleImputer
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import average_precision_score, roc_auc_score
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler

WORK = Path(__file__).resolve().parent
DATA = WORK.parent / '路线B_同城真实生活UGC_补样后300条有效版.xlsx'
SEED = 20261230
METRICS = ['digg_count', 'comment_count', 'share_count', 'collect_count']
POSITIVE_RULE = '四项互动在训练集中的弱经验分布函数（<=x的比例）等权平均，S>=0.70'
PRECISION_FLOOR = 0.60
THRESHOLDS = [round(x, 2) for x in np.arange(0.05, 0.951, 0.05)]


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def write_json(path, value):
    Path(path).write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')


def load_data():
    wb = load_workbook(DATA, data_only=True, read_only=True)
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
            'author_group': ws.cell(r, 6).value,
            'published_at': pd.Timestamp(ws.cell(r, 7).value),
            'collected_at': pd.Timestamp(ws.cell(r, 8).value),
            'duration': float(ws.cell(r, 10).value) if ws.cell(r, 10).value is not None else np.nan,
            'digg_count': int(ws.cell(r, 11).value),
            'comment_count': int(ws.cell(r, 12).value),
            'share_count': int(ws.cell(r, 13).value),
            'collect_count': int(ws.cell(r, 14).value),
            'source_url': ws.cell(r, 16).value,
            'topic': ws.cell(r, 21).value or ws.cell(r, 5).value,
        })
    df = pd.DataFrame(rows)
    assert len(df) == 300
    assert df['sample_id'].nunique() == 300 and df['aweme_id'].nunique() == 300
    df = df.sort_values(['published_at', 'aweme_id'], ascending=True).reset_index(drop=True)
    df['publish_hour'] = df['published_at'].dt.hour.astype(int)
    df['publish_weekday'] = df['published_at'].dt.weekday.astype(str)
    df['duration_log'] = np.log1p(df['duration'].clip(lower=0))
    return df


def make_split(df):
    split = pd.Series([''] * len(df), index=df.index, dtype=str)
    split.iloc[:180] = 'train'
    split.iloc[180:240] = 'validation'
    split.iloc[240:] = 'test_locked'
    df = df.copy()
    df['split'] = split
    test_lock_rows = [
        {'sample_id': r.sample_id, 'aweme_id': r.aweme_id, 'published_at': r.published_at.isoformat()}
        for r in df[df['split'] == 'test_locked'].itertuples()
    ]
    canonical = json.dumps(test_lock_rows, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    lock_hash = hashlib.sha256(canonical).hexdigest()
    split_dir = WORK / '开发阶段'
    split_dir.mkdir(parents=True, exist_ok=True)
    df[['sample_id', 'aweme_id', 'published_at', 'author_group', 'split']].to_csv(
        split_dir / '时间切分.csv', index=False, encoding='utf-8-sig')
    write_json(split_dir / '最终测试集锁.json', {
        'locked_at': datetime.now().isoformat(),
        'data_file': DATA.name,
        'data_sha256': sha256(DATA),
        'rule': '按发布时间升序，180训练／60验证／60最终测试；不按互动量排序',
        'test_rows': test_lock_rows,
        'test_lock_sha256': lock_hash,
        'positive_rule': POSITIVE_RULE,
        'threshold_rule': '仅看验证集：精确率>=0.60时最大化召回，再以F1、精确率、较高阈值依次破平；若无方案达到0.60，则最大化F1，再以精确率、较高阈值破平。',
        'test_outcomes_used_in_develop': False,
    })
    return df, lock_hash


def add_labels(df, reference):
    result = df.copy()
    for metric in METRICS:
        ref = np.sort(reference[metric].to_numpy(dtype=float))
        values = result[metric].to_numpy(dtype=float)
        # 弱经验分布函数F(x)=P(X<=x)，训练集外的数据也只能查训练参照。
        result[f'{metric}_pct'] = np.searchsorted(ref, values, side='right') / len(ref)
    result['score_S'] = result[[f'{m}_pct' for m in METRICS]].mean(axis=1)
    result['high_potential'] = (result['score_S'] >= 0.70).astype(int)
    return result


def context_preprocessor():
    numeric = Pipeline([('impute', SimpleImputer(strategy='median')), ('scale', StandardScaler())])
    categorical = Pipeline([
        ('impute', SimpleImputer(strategy='most_frequent')),
        ('onehot', OneHotEncoder(handle_unknown='ignore')),
    ])
    return ColumnTransformer([
        ('numeric', numeric, ['duration_log', 'publish_hour']),
        ('categorical', categorical, ['publish_weekday', 'topic']),
    ])


def fit_models(train, model_name, C, class_weight):
    context = context_preprocessor()
    x_train_context = context.fit_transform(train)
    classifier = LogisticRegression(C=C, class_weight=class_weight, max_iter=4000, random_state=SEED)
    if model_name == '仅上下文基线':
        classifier.fit(x_train_context, train['high_potential'])
        return {'context': context, 'classifier': classifier, 'vectorizer': None}
    if model_name == '上下文与文本结合':
        vectorizer = TfidfVectorizer(
            analyzer='char', ngram_range=(2, 4), min_df=2, max_df=0.95,
            max_features=20000, sublinear_tf=True, dtype=np.float64,
        )
        x_train_text = vectorizer.fit_transform(train['text'])
        x_train = hstack([x_train_text, x_train_context], format='csr')
        classifier.fit(x_train, train['high_potential'])
        return {'context': context, 'classifier': classifier, 'vectorizer': vectorizer}
    raise ValueError(model_name)


def predict_scores(model, model_name, frame):
    x_context = model['context'].transform(frame)
    if model_name == '仅上下文基线':
        x = x_context
    else:
        x = hstack([model['vectorizer'].transform(frame['text']), x_context], format='csr')
    return model['classifier'].predict_proba(x)[:, 1]


def counts_at_threshold(y, score, threshold):
    actual = np.asarray(y, dtype=int)
    pred = (np.asarray(score, dtype=float) >= threshold).astype(int)
    tp = int(((actual == 1) & (pred == 1)).sum())
    fp = int(((actual == 0) & (pred == 1)).sum())
    tn = int(((actual == 0) & (pred == 0)).sum())
    fn = int(((actual == 1) & (pred == 0)).sum())
    precision = tp / (tp + fp) if tp + fp else 0.0
    recall = tp / (tp + fn) if tp + fn else 0.0
    f1_pos = 2 * tp / (2 * tp + fp + fn) if 2 * tp + fp + fn else 0.0
    f1_neg = 2 * tn / (2 * tn + fp + fn) if 2 * tn + fp + fn else 0.0
    return {
        'threshold': float(threshold), 'TP': tp, 'FP': fp, 'TN': tn, 'FN': fn,
        'precision': precision, 'recall': recall, 'f1_positive': f1_pos,
        'f1_negative': f1_neg, 'macro_f1': (f1_pos + f1_neg) / 2,
        'precision_floor_met': precision >= PRECISION_FLOOR and tp + fp > 0,
    }


def selection_key(row):
    if row['precision_floor_met']:
        return (1, row['recall'], row['f1_positive'], row['precision'], row['threshold'])
    return (0, row['f1_positive'], row['precision'], row['threshold'])


def selection_key_without_floor(row):
    return (row['f1_positive'], row['precision'], row['threshold'])


def choose_row(rows):
    eligible = [row for row in rows if row['precision_floor_met']]
    if eligible:
        return max(eligible, key=lambda row: (row['recall'], row['f1_positive'], row['precision'], row['threshold']))
    return max(rows, key=selection_key_without_floor)


def full_metrics(y, score, threshold):
    result = counts_at_threshold(y, score, threshold)
    actual = np.asarray(y, dtype=int)
    score = np.asarray(score, dtype=float)
    result['pr_auc'] = float(average_precision_score(actual, score))
    result['roc_auc'] = float(roc_auc_score(actual, score)) if len(set(actual)) == 2 else None
    for k in (10, 20):
        order = np.lexsort((np.arange(len(score)), -score))[:k]
        result[f'precision_at_{k}'] = float(actual[order].mean())
    return result


def develop():
    df, lock_hash = make_split(load_data())
    train_raw = df[df['split'] == 'train'].copy()
    validation_raw = df[df['split'] == 'validation'].copy()
    train = add_labels(train_raw, train_raw)
    validation = add_labels(validation_raw, train_raw)
    development = WORK / '开发阶段'
    all_rows = []
    selected = {}
    selected_val_predictions = []

    majority = int(train['high_potential'].mean() >= 0.5)
    val_score = np.full(len(validation), float(majority))
    majority_metrics = full_metrics(validation['high_potential'], val_score, 0.5)
    selected['最笨基线'] = {
        'rule': f'训练集多数类={majority}，所有样本固定预测该类', 'threshold': 0.5,
        'validation': majority_metrics,
    }

    for model_name in ['仅上下文基线', '上下文与文本结合']:
        candidates = []
        for C in (0.1, 1.0, 10.0):
            for class_weight in (None, 'balanced'):
                model = fit_models(train, model_name, C, class_weight)
                score = predict_scores(model, model_name, validation)
                for threshold in THRESHOLDS:
                    row = {
                        'model': model_name, 'C': C,
                        'class_weight': 'balanced' if class_weight else 'none',
                        **counts_at_threshold(validation['high_potential'], score, threshold),
                    }
                    candidates.append(row)
                    all_rows.append(row)
        chosen = choose_row(candidates)
        C = float(chosen['C'])
        class_weight = 'balanced' if chosen['class_weight'] == 'balanced' else None
        model = fit_models(train, model_name, C, class_weight)
        val_score = predict_scores(model, model_name, validation)
        threshold = float(chosen['threshold'])
        selected[model_name] = {
            'C': C, 'class_weight': class_weight, 'threshold': threshold,
            'validation': full_metrics(validation['high_potential'], val_score, threshold),
            'validation_candidates': len(candidates),
        }
        pred = (val_score >= threshold).astype(int)
        out = validation[['sample_id', 'aweme_id', 'published_at', 'text', 'topic', 'duration',
                          'publish_hour', 'publish_weekday', 'score_S', 'high_potential', 'source_url']].copy()
        out['model'] = model_name
        out['score'] = val_score
        out['prediction'] = pred
        out['error_type'] = [
            '误报FP' if p == 1 and y == 0 else '漏报FN' if p == 0 and y == 1 else '正确'
            for y, p in zip(out['high_potential'], pred)
        ]
        selected_val_predictions.append(out)

    pd.DataFrame(all_rows).to_csv(development / '验证集全部调参记录.csv', index=False, encoding='utf-8-sig')
    pd.concat(selected_val_predictions, ignore_index=True).to_csv(
        development / '验证集入选方案预测.csv', index=False, encoding='utf-8-sig')
    summary = {
        'created_at': datetime.now().isoformat(),
        'seed': SEED,
        'test_lock_sha256': lock_hash,
        'data_sha256': sha256(DATA),
        'positive_rule': POSITIVE_RULE,
        'precision_floor': PRECISION_FLOOR,
        'thresholds': THRESHOLDS,
        'split': {},
        'author_overlap': {},
        'selected': selected,
    }
    for name, part in df.groupby('split', sort=False):
        summary['split'][name] = {
            'n': len(part), 'start': part['published_at'].min().isoformat(),
            'end': part['published_at'].max().isoformat(), 'authors': part['author_group'].nunique(),
        }
        if name != 'test_locked':
            labelled = train if name == 'train' else validation
            summary['split'][name]['positive'] = int(labelled['high_potential'].sum())
            summary['split'][name]['negative'] = int((1 - labelled['high_potential']).sum())
    train_authors = set(train_raw['author_group'])
    val_authors = set(validation_raw['author_group'])
    summary['author_overlap']['train_validation'] = len(train_authors & val_authors)
    # 只统计测试账号是否曾在开发侧出现，不读取测试互动或标签。
    test_authors = set(df[df['split'] == 'test_locked']['author_group'])
    summary['author_overlap']['development_test'] = len((train_authors | val_authors) & test_authors)
    write_json(development / '入选配置与开发摘要.json', summary)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    print('开发阶段完成：未计算或输出最终测试集互动标签、预测和成绩。')


def evaluate():
    development = WORK / '开发阶段'
    result_dir = WORK / '锁死测试结果'
    metrics_path = result_dir / '三档测试指标.csv'
    if metrics_path.exists():
        raise SystemExit('最终测试已经评估。为避免对着测试集反复调参，默认拒绝重复运行。')
    config = json.loads((development / '入选配置与开发摘要.json').read_text(encoding='utf-8'))
    lock = json.loads((development / '最终测试集锁.json').read_text(encoding='utf-8'))
    if sha256(DATA) != lock['data_sha256'] or sha256(DATA) != config['data_sha256']:
        raise SystemExit('数据文件哈希变化，停止最终评估。')
    df = load_data()
    split_csv = pd.read_csv(development / '时间切分.csv', dtype={'aweme_id': str})
    split_map = split_csv.set_index('sample_id')['split'].to_dict()
    df['split'] = df['sample_id'].map(split_map)
    test_rows = [
        {'sample_id': r.sample_id, 'aweme_id': r.aweme_id, 'published_at': r.published_at.isoformat()}
        for r in df[df['split'] == 'test_locked'].itertuples()
    ]
    canonical = json.dumps(test_rows, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    if hashlib.sha256(canonical).hexdigest() != lock['test_lock_sha256']:
        raise SystemExit('最终测试集成员或时间发生变化，停止评估。')
    train_raw = df[df['split'] == 'train'].copy()
    test_raw = df[df['split'] == 'test_locked'].copy()
    train = add_labels(train_raw, train_raw)
    test = add_labels(test_raw, train_raw)
    result_dir.mkdir(parents=True, exist_ok=True)
    all_metrics = []
    all_predictions = []

    majority = int(train['high_potential'].mean() >= 0.5)
    score = np.full(len(test), float(majority))
    metric = {'model': '最笨基线', **full_metrics(test['high_potential'], score, 0.5)}
    all_metrics.append(metric)
    pred = np.full(len(test), majority, dtype=int)
    out = test[['sample_id', 'aweme_id', 'published_at', 'text', 'topic', 'duration', 'publish_hour',
                'publish_weekday', 'digg_count', 'comment_count', 'share_count', 'collect_count',
                'digg_count_pct', 'comment_count_pct', 'share_count_pct', 'collect_count_pct',
                'score_S', 'high_potential', 'source_url']].copy()
    out['model'] = '最笨基线'
    out['score'] = score
    out['prediction'] = pred
    all_predictions.append(out)

    for model_name in ['仅上下文基线', '上下文与文本结合']:
        selected = config['selected'][model_name]
        model = fit_models(train, model_name, float(selected['C']), selected['class_weight'])
        score = predict_scores(model, model_name, test)
        threshold = float(selected['threshold'])
        metric = {'model': model_name, **full_metrics(test['high_potential'], score, threshold)}
        all_metrics.append(metric)
        pred = (score >= threshold).astype(int)
        out = test[['sample_id', 'aweme_id', 'published_at', 'text', 'topic', 'duration', 'publish_hour',
                    'publish_weekday', 'digg_count', 'comment_count', 'share_count', 'collect_count',
                    'digg_count_pct', 'comment_count_pct', 'share_count_pct', 'collect_count_pct',
                    'score_S', 'high_potential', 'source_url']].copy()
        out['model'] = model_name
        out['score'] = score
        out['prediction'] = pred
        all_predictions.append(out)

    metrics = pd.DataFrame(all_metrics)
    metrics.to_csv(metrics_path, index=False, encoding='utf-8-sig')
    predictions = pd.concat(all_predictions, ignore_index=True)
    predictions['error_type'] = [
        '误报FP' if p == 1 and y == 0 else '漏报FN' if p == 0 and y == 1 else '正确'
        for y, p in zip(predictions['high_potential'], predictions['prediction'])
    ]
    predictions.to_csv(result_dir / '三档测试集逐条预测.csv', index=False, encoding='utf-8-sig')
    write_json(result_dir / '最终评估回执.json', {
        'evaluated_at': datetime.now().isoformat(),
        'test_lock_sha256': lock['test_lock_sha256'],
        'data_sha256': sha256(DATA),
        'test_n': len(test), 'test_positive': int(test['high_potential'].sum()),
        'test_negative': int((1 - test['high_potential']).sum()),
        'development_test_author_overlap': config['author_overlap']['development_test'],
        'test_used_for_model_or_threshold_selection': False,
        'metrics': all_metrics,
    })
    print(metrics.to_string(index=False))
    print('最终测试样本', len(test), '正类', int(test['high_potential'].sum()), '负类', int((1-test['high_potential']).sum()))
    print('最终评估完成，结果已锁定。')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('phase', choices=['develop', 'evaluate'])
    args = parser.parse_args()
    if args.phase == 'develop':
        develop()
    else:
        evaluate()
