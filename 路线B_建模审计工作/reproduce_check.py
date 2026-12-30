#!/usr/bin/env python3
"""路线B｜一条命令复算三档测试指标（只读，不修改原始提交包）。

用法（在本文件所在目录执行）：

    python3 reproduce_check.py

流程：
1. 校验 300 条主表 xlsx 的 SHA-256 与开发摘要、测试锁一致；
2. 校验最终测试集 60 条成员的哈希锁一致；
3. 把工作目录复制到临时目录，删掉已存档的锁死测试结果，重新运行
   model_pipeline.py evaluate 复算三档指标；
4. 与包内存档的三档测试指标逐字段比对，打印 PASS / FAIL。

不会改动原始包里任何文件；临时目录用后即删。
"""
from __future__ import annotations

import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

WORK = Path(__file__).resolve().parent          # 路线B_建模审计工作/
ROOT = WORK.parent                               # 提交包根目录
DATA = ROOT / '路线B_同城真实生活UGC_补样后300条有效版.xlsx'
SAVED = WORK / '锁死测试结果' / '三档测试指标.csv'
RESULT_FILES = ['三档测试指标.csv', '三档测试集逐条预测.csv', '最终评估回执.json']
NUMERIC = ['threshold', 'TP', 'FP', 'TN', 'FN', 'precision', 'recall',
           'f1_positive', 'f1_negative', 'macro_f1', 'pr_auc', 'roc_auc',
           'precision_at_10', 'precision_at_20']
BOOL = ['precision_floor_met']


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def line(ok: bool, text: str) -> bool:
    print(('PASS  ' if ok else 'FAIL  ') + text)
    return ok


def main() -> int:
    if not DATA.exists():
        print('找不到数据文件：', DATA)
        return 2
    config = json.loads((WORK / '开发阶段' / '入选配置与开发摘要.json').read_text(encoding='utf-8'))
    lock = json.loads((WORK / '开发阶段' / '最终测试集锁.json').read_text(encoding='utf-8'))

    ok = True
    h = sha256(DATA)
    print('数据文件:', DATA.name)
    print('SHA-256 :', h)
    ok &= line(h == lock['data_sha256'], 'data_sha256 与最终测试锁一致')
    ok &= line(h == config['data_sha256'], 'data_sha256 与开发摘要一致')

    # 测试集锁：把锁里的 60 条成员重新序列化，哈希应等于 test_lock_sha256
    canonical = json.dumps(lock['test_rows'], ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    ok &= line(hashlib.sha256(canonical).hexdigest() == lock['test_lock_sha256'],
               '测试集锁 60 条成员哈希一致（test_lock_sha256=%s…）' % lock['test_lock_sha256'][:12])

    import pandas as pd

    saved = pd.read_csv(SAVED)
    with tempfile.TemporaryDirectory(prefix='lb_repro_') as tmp:
        tmp = Path(tmp)
        shutil.copy2(DATA, tmp / DATA.name)
        shutil.copytree(WORK, tmp / WORK.name)
        for name in RESULT_FILES:
            (tmp / WORK.name / '锁死测试结果' / name).unlink(missing_ok=True)
        print('\n复算：在临时目录重新运行 model_pipeline.py evaluate …')
        proc = subprocess.run([sys.executable, 'model_pipeline.py', 'evaluate'],
                              cwd=tmp / WORK.name, capture_output=True, text=True)
        if proc.returncode != 0:
            print('复算失败：\n', proc.stderr[-2000:], proc.stdout[-2000:])
            return 2
        recomputed = pd.read_csv(tmp / WORK.name / '锁死测试结果' / '三档测试指标.csv')

    print('\n三档指标（复算值 / 存档值）')
    all_ok = True
    for _, row in saved.iterrows():
        name = row['model']
        new = recomputed.loc[recomputed['model'] == name].iloc[0]
        diffs = []
        for col in NUMERIC:
            a, b = float(row[col]), float(new[col])
            if abs(a - b) > 1e-9:
                diffs.append('%s %s→%s' % (col, a, b))
        for col in BOOL:
            if bool(row[col]) != bool(new[col]):
                diffs.append('%s' % col)
        print('  %-12s TP=%d FP=%d TN=%d FN=%d | P=%.3f R=%.3f Macro-F1=%.3f PR-AUC=%.3f | %s' % (
            name, new['TP'], new['FP'], new['TN'], new['FN'], new['precision'],
            new['recall'], new['macro_f1'], new['pr_auc'], '一致' if not diffs else '不一致 ' + '; '.join(diffs)))
        all_ok &= not diffs
    ok &= line(bool(all_ok), '三档指标 16 个数值字段与存档逐位一致')
    print('\n结论：' + ('复算通过（PASS）' if ok else '存在不一致（FAIL）'))
    return 0 if ok else 1


if __name__ == '__main__':
    raise SystemExit(main())
