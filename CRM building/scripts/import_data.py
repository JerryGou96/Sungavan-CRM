#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从 CSV 导入自有数据。

用法：
    # 1) 先生成 CSV 模板（只有表头，无数据行）
    python3 scripts/import_data.py --templates

    # 2) 把数据填进 data/import/<表key>.csv，表头 = 字段名（见 schema/tables.json）
    python3 scripts/import_data.py                 # 导入所有存在的 CSV
    python3 scripts/import_data.py --table cust   # 只导某一张表
    python3 scripts/import_data.py --replace      # 导入前先清空该表

CSV 首行是字段名，其余每行一条记录。字段值一律按字符串读入，
数字/金额列会自动尝试转成数字。不存在的字段会被忽略并在结尾提示。
"""
import argparse
import csv
import os
import sys

PKG = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(PKG, 'src'))

import config          # noqa: E402
import local_db        # noqa: E402

IMPORT_DIR = os.path.join(config.DATA_DIR, 'import')


def templates():
    os.makedirs(IMPORT_DIR, exist_ok=True)
    for t in local_db.all_tables():
        p = os.path.join(IMPORT_DIR, t['key'] + '.csv')
        if os.path.exists(p):
            print('  已存在，跳过:', p)
            continue
        with open(p, 'w', encoding='utf-8', newline='') as f:
            csv.writer(f).writerow([x['name'] for x in t['fields']])
        print('  生成:', p)
    print('\n填入数据后运行: python3 scripts/import_data.py')


def _coerce(v):
    if v is None or v == '':
        return ''
    s = str(v).strip()
    # 纯数字（含小数/负号/千分位）转成 number，便于排序与金额计算
    cleaned = s.replace(',', '')
    try:
        if cleaned and (cleaned.replace('.', '', 1).replace('-', '', 1).isdigit()):
            return float(cleaned) if '.' in cleaned else int(cleaned)
    except ValueError:
        pass
    return s


def import_one(t, replace=False):
    p = os.path.join(IMPORT_DIR, t['key'] + '.csv')
    if not os.path.exists(p):
        return None
    with open(p, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.DictReader(f))
    if not rows:
        return 0
    known = {x['name'] for x in t['fields']}
    unknown = set()
    recs = []
    for r in rows:
        props = {}
        for k, v in r.items():
            if k is None:
                continue
            k = k.strip()
            if k not in known:
                unknown.add(k)
                continue
            if k in ('_id', 'record_id'):
                continue
            props[k] = _coerce(v)
        if any(str(v).strip() for v in props.values()):
            recs.append(props)
    if replace:
        local_db.purge(t['id'])
    res = local_db.add(t['id'], recs)
    n = sum(1 for x in res['results'] if x.get('success'))
    if unknown:
        print('    ⚠ 忽略未知字段: %s' % ', '.join(sorted(unknown)))
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--templates', action='store_true', help='生成空 CSV 模板')
    ap.add_argument('--table', help='只导入指定表 key')
    ap.add_argument('--replace', action='store_true', help='导入前清空该表')
    a = ap.parse_args()

    config.ensure_dirs()
    local_db.init_db(verbose=False)
    if a.templates:
        return templates()

    targets = [t for t in local_db.all_tables()
               if not a.table or t['key'] == a.table]
    if a.table and not targets:
        raise SystemExit('未知表 key: %s（可用：%s）' %
                         (a.table, ', '.join(t['key'] for t in local_db.all_tables())))
    total = 0
    for t in targets:
        n = import_one(t, replace=a.replace)
        if n is None:
            continue
        print('  %-6s %-24s +%d 行' % (t['key'], t['name'], n))
        total += n
    print('\n共导入 %d 行。刷新页面即可看到数据。' % total)


if __name__ == '__main__':
    main()
