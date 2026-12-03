#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""待回款 Excel/CSV → 「待回款明细」表 (9JEOGEMv35eJZNyGI0mHTv)

设计约定（重要）：
  - 全量替换语义：每次导入先备份旧表，再清空重灌（历史也是按截图重算的）
  - 忠实照录：源文件某行金额为空就留空，**不要**按 PI 向下填充或向上归并。
    原表里「一个 PI 只有第一行有金额」是整单合并的标记，改动会破坏回款图合并判断
  - 列名自适应：按关键词识别，认不出就报错退出，不做猜测式写入

用法：
  python3 osd_import.py <文件> --dry-run
  python3 osd_import.py <文件> --apply
"""
import argparse
import csv
import json
import os
import sys
from datetime import datetime

import dbx

OSD_DB = '9JEOGEMv35eJZNyGI0mHTv'
BACKUP_DIR = os.path.dirname(os.path.abspath(__file__))

TARGETS = ['客户', 'PO', 'PI编号', '产品名称', '数量', '待回款金额', '单价']
KEYWORDS = {
    '客户': ['客户', 'customer', 'client'],
    'PO': ['po', 'po号', 'po no'],
    'PI编号': ['pi', 'pi号', 'pi no', 'invoice'],
    '产品名称': ['产品', '型号', 'product', 'model', '品名'],
    '数量': ['数量', 'qty', 'quantity', '待回款数量'],
    '待回款金额': ['待回款', '未回款', 'outstanding', '余额', 'balance'],
    '单价': ['单价', 'unit price', 'price'],
}
NUMERIC = {'数量', '待回款金额', '单价'}


def read_rows(path):
    """返回 (表头list, 数据行list-of-list)。支持 xlsx / csv。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.csv',):
        with open(path, encoding='utf-8-sig') as fh:
            rows = list(csv.reader(fh))
        return rows[0], rows[1:]
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    grid = [[('' if c is None else str(c).strip()) for c in r]
            for r in ws.iter_rows(values_only=True)]
    grid = [r for r in grid if any(r)]
    if not grid:
        return [], []
    # 表头 = 首个非空行
    return grid[0], grid[1:]


def map_columns(header):
    """表头 → {目标字段: 列下标}。缺任一必填字段则返回 (None, 缺列表)。"""
    low = [str(h or '').strip().lower() for h in header]
    idx, missing = {}, []
    for tgt in TARGETS:
        hit = None
        for kw in KEYWORDS[tgt]:
            for i, cell in enumerate(low):
                if i in idx.values():
                    continue
                if cell == kw or kw in cell:
                    hit = i
                    break
            if hit is not None:
                break
        if hit is None:
            missing.append(tgt)
        else:
            idx[tgt] = hit
    # '数量' 被 '待回款数量' 抢走时不影响；'待回款金额' 需先于通用金额
    return (None, missing) if missing else (idx, [])


def to_num(v):
    if v is None or v == '':
        return None
    s = str(v).strip().replace(',', '').replace('$', '').replace('¥', '')
    neg = s.startswith('(') and s.endswith(')')
    if neg:
        s = s[1:-1]
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if neg else n


def parse(path):
    header, raw = read_rows(path)
    if not header:
        raise SystemExit('文件为空或无表头：%s' % path)
    idx, missing = map_columns(header)
    if missing:
        raise SystemExit(
            '无法识别列 [%s]，请确认表头含这些含义的列。实际表头=%s'
            % ('/'.join(missing), header))
    out = []
    for r in raw:
        if not any(str(c or '').strip() for c in r):
            continue
        rec = {}
        for tgt in TARGETS:
            cell = r[idx[tgt]] if idx[tgt] < len(r) else ''
            rec[tgt] = (to_num(cell) if tgt in NUMERIC
                        else str(cell or '').strip())
        if not rec['产品名称'] and rec['待回款金额'] is None:
            continue        # 空行/小计无产品行的兜底跳过
        out.append(rec)
    return out


def render(records, limit=8):
    lines = ['%d 行待导入（预览前 %d 行）：' % (len(records), min(limit, len(records)))]
    for r in records[:limit]:
        lines.append('  %-14s %-10s %-18s %-34s qty=%-6s amt=%s' %
                     (r['客户'] or '—', r['PO'] or '—', r['PI编号'] or '—',
                      (r['产品名称'] or '')[:34], r['数量'],
                      r['待回款金额'] if r['待回款金额'] is not None else '—'))
    total = sum(r['待回款金额'] or 0 for r in records)
    has_amt = [r for r in records if r['待回款金额'] is not None]
    lines.append('合计行 %d / 有金额行 %d / 金额合计 %s' %
                 (len(records), len(has_amt), '{:,.2f}'.format(total)))
    return '\n'.join(lines)


def apply_rows(records):
    """备份 → 清空 → 写入。返回删除/写入条数。"""
    snap = dbx.query(OSD_DB, page_size=500).get('results') or []
    if snap:
        bak = os.path.join(
            BACKUP_DIR, 'backup_osd_%s.json' % datetime.now().strftime('%Y%m%d_%H%M%S'))
        with open(bak, 'w', encoding='utf-8') as fh:
            json.dump(snap, fh, ensure_ascii=False, indent=1)
        print('已备份 %d 条 → %s' % (len(snap), os.path.basename(bak)))
    removed = dbx.purge(OSD_DB)
    payload = []
    for r in records:
        props = {
            '客户': {'text': r['客户'] or ''},
            'PO': {'text': r['PO'] or ''},
            'PI编号': {'text': r['PI编号'] or ''},
            '产品名称': {'text': r['产品名称'] or ''},
        }
        if r['数量'] is not None:
            props['数量'] = {'number': r['数量']}
        if r['待回款金额'] is not None:
            props['待回款金额'] = {'currency': r['待回款金额']}
        if r['单价'] is not None:
            props['单价'] = {'currency': r['单价']}
        payload.append(props)
    added = dbx.add(OSD_DB, payload)
    return removed, added


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('file')
    ap.add_argument('--apply', action='store_true', help='写库；不加则仅预览')
    a = ap.parse_args()
    if not os.path.exists(a.file):
        raise SystemExit('文件不存在：%s' % a.file)
    records = parse(a.file)
    print(render(records))
    if not a.apply:
        print('\n这是 dry-run，加 --apply 才写库（会先备份再全量替换）。')
        return
    if not records:
        print('无有效数据行，终止，表未被改动。')
        return
    removed, added = apply_rows(records)
    print('待回款明细：替换 %d 条 → 写入 %d 条' % (removed, added))
    if added != len(records):
        print('!! 写入数与解析数不一致 (%d/%d)，请复核' % (added, len(records)))


if __name__ == '__main__':
    sys.exit(main())
