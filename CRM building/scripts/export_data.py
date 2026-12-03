#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 14 张表全量导出为 CSV（备份 / 迁移 / 交给同事复现用）。

    python3 scripts/export_data.py
    python3 scripts/export_data.py --out /path/to/dir

导出文件可直接被 scripts/import_data.py 读回（同一套表头）。
"""
import argparse
import csv
import os
import sys

PKG = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(PKG, 'src'))

import config          # noqa: E402
import local_db        # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--out', default=os.path.join(config.DATA_DIR, 'export'))
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)

    total = 0
    for t in local_db.all_tables():
        rows = local_db.query(t['id'], page_size=10 ** 9)['results']
        p = os.path.join(a.out, t['key'] + '.csv')
        fields = [x['name'] for x in t['fields']]
        with open(p, 'w', encoding='utf-8', newline='') as f:
            w = csv.DictWriter(f, fieldnames=['_id'] + fields,
                               extrasaction='ignore')
            w.writeheader()
            for r in rows:
                w.writerow({k: r.get(k, '') for k in ['_id'] + fields})
        total += len(rows)
        print('  %-6s %-24s %5d 行 -> %s' % (t['key'], t['name'], len(rows), p))
    print('\n共导出 %d 行到 %s' % (total, a.out))


if __name__ == '__main__':
    main()
