# -*- coding: utf-8 -*-
"""客户历史成交价 —— 落库 / 刷新 / 查询的共享逻辑。

设计口径（Jerry 2026-11-13 定）：
  - 数据一行不改、不合并、不归一化。原文型号原样入库。
  - 「历史最低价」不是存储字段，而是查询时当前筛选结果的最小值。
  - 同一产品不同写法靠关键词当场圈定范围，不预先分组。
  - 带 *N 的整包价按 N 折算成单件；组合套装行（型号含 +）标记出来、查询默认排除。
  - 官方标准价只用 exact / alias 两种可信匹配，模糊匹配留空，避免挂错条目。

表：客户历史成交价 `ajjVseYOLbM5U8o7YAZDIZ`
"""
import os
import re
import glob
import json
import sys
from datetime import datetime, timedelta, timezone

import openpyxl

BASE = os.path.dirname(os.path.abspath(__file__))
if BASE not in sys.path:
    sys.path.insert(0, BASE)

import daily_sync as ds
import match_price as mp
import dbx
import config

DB_ID = 'ajjVseYOLbM5U8o7YAZDIZ'

# 找最新一份正式《客户订单情况》Excel（排除「模拟」测试文件）
EXCEL_GLOBS = config.EXCEL_GLOBS

CUSTOMER_ALIAS = json.load(open(os.path.join(
    config.PKG_DIR, 'config', 'customers.json'), encoding='utf-8'))['alias']


def now_cst():
    return datetime.now(timezone(timedelta(hours=8)))


def latest_excel():
    hits = []
    for g in EXCEL_GLOBS:
        for f in glob.glob(g):
            name = os.path.basename(f)
            if '模拟' in name:
                continue
            hits.append(f)
    if not hits:
        raise RuntimeError('找不到《客户订单情况》Excel')
    return max(hits, key=os.path.getmtime)


def official_quotes():
    """通用报价表 58 条（腾讯文档权威价回流结果）。"""
    rows = dbx.query('sZIhhk2Ygvup8aizFSxqG6', 500).get('results') or []
    out = []
    for r in rows:
        p = r.get('properties') or r
        if p.get('产品名'):
            out.append({'产品名': p['产品名'],
                        '价格': float(p['常规售价']) if p.get('常规售价') else None,
                        '最低售价': None, '每箱数量': p.get('MOQ'), 'SKU': ''})
    return out


def build_rows(excel_path):
    """Excel 逐行明细 → 待写入的 properties map 列表。"""
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    lines, _ = ds.parse_orders(wb)
    wb.close()

    Q = official_quotes()
    batch = now_cst().strftime('%Y-%m-%d %H:%M')
    src = os.path.basename(excel_path)
    out = []
    for l in lines:
        model = str(l.get('model') or '').strip()
        price = l.get('price')
        if not model or not price:
            continue
        unit, pack = ds.unit_price(model, price)
        how, q = mp.match(model, Q)
        std = q['价格'] if (q and how in ('exact', 'alias') and q.get('价格')) else None
        date = str(l.get('date') or '')[:10] or None

        rec = {
            '客户': {'text': str(l.get('cust') or '')},
            '原文型号': {'text': model},
            '成交单价': {'currency': round(unit, 2)},
            '每箱数量': {'number': pack},
            '组合套装': {'text': '是' if '+' in model else ''},
            '来源文件': {'text': src},
            '批次': {'text': batch},
        }
        if date:
            rec['成交日期'] = {'date': date}
        if l.get('qty') is not None:
            rec['数量'] = {'number': l['qty']}
        if l.get('amt') is not None:
            rec['金额'] = {'currency': l['amt']}
        if l.get('po'):
            rec['PO'] = {'text': str(l['po'])}
        if l.get('pi'):
            rec['PI'] = {'text': str(l['pi'])}
        if std:
            rec['官方标准价'] = {'currency': std}
        out.append(rec)
    return out


def sync(excel_path=None, min_rows=100):
    """全量重建价格流水表（清旧写新）。返回 (ok, 消息)。"""
    excel_path = excel_path or latest_excel()
    if not os.path.isfile(excel_path):
        return False, '文件不存在：%s' % excel_path
    rows = build_rows(excel_path)
    if len(rows) < min_rows:
        return False, '只解析出 %d 行（少于 %d），疑似文件不对，已拒绝写库' % (len(rows), min_rows)

    # 备份当前表内容，写失败可回滚
    old = _raw_rows()
    backup = os.path.join(BASE, 'backup_price_%s.json' % now_cst().strftime('%Y%m%d_%H%M%S'))
    json.dump(old, open(backup, 'w', encoding='utf-8'), ensure_ascii=False)

    deleted = _purge_all()
    added = dbx.add(DB_ID, rows, batch=20)
    check = len(_raw_rows())
    if check != len(rows):
        return False, ('写入后回查 %d 行，预期 %d 行；已留存备份 %s'
                       % (check, len(rows), os.path.basename(backup)))
    dates = sorted(r['成交日期']['date'][:10] for r in rows if '成交日期' in r)
    return True, ('已刷新：%s ｜ %d 行（清旧 %d / 写入 %d）｜ 日期 %s ~ %s ｜ 备份 %s'
                  % (os.path.basename(excel_path), check, deleted, added,
                     dates[0] if dates else '—', dates[-1] if dates else '—',
                     os.path.basename(backup)))


def _raw_rows():
    """分页拉取全部原始记录（含 record_id）。

    ⚠️ 资料库查询接口单页上限 200 条，page_size 传 500 也只给 200，
    必须靠 next_cursor 翻页；否则回查 / 清空都会只处理第一页。
    """
    out, cursor = [], None
    for _ in range(20):
        payload = {'database_id': DB_ID, 'page_size': 500}
        if cursor:
            payload['start_cursor'] = cursor
        r = dbx.call('query_database_record', payload)
        rows = r.get('results') or []
        out.extend(rows)
        cursor = r.get('next_cursor')
        if not r.get('has_more') or not cursor or not rows:
            break
    return out


def all_rows():
    return [x.get('properties') or x for x in _raw_rows()]


def _purge_all():
    """分页取全部 record_id 再删，避免只清掉第一页造成重复数据。"""
    ids = [x.get('record_id') for x in _raw_rows() if x.get('record_id')]
    return dbx.delete(DB_ID, ids, batch=50) if ids else 0


def customers():
    return sorted(set(str(r.get('客户') or '') for r in all_rows() if r.get('客户')))


def resolve_customer(text, custs=None):
    """客户名模糊匹配；返回 (正式名, 候选列表, 是否有歧义)。"""
    custs = custs or customers()
    s = str(text or '').strip().lower()
    if not s:
        return None, custs, False
    if s in CUSTOMER_ALIAS:
        return CUSTOMER_ALIAS[s], custs, False
    exact = [c for c in custs if c.lower() == s]
    if len(exact) == 1:
        return exact[0], custs, False
    hits = [c for c in custs if s in c.lower() or c.lower() in s]
    if len(hits) == 1:
        return hits[0], custs, False
    return None, hits or custs, len(hits) > 1


def money(v):
    if v is None or v == '':
        return '—'
    try:
        return '$%s' % format(float(v), ',.2f')
    except Exception:
        return str(v)


def search(cust=None, kw='', exclude_combo=True):
    """返回 (stats, rows)。kw 对原文型号做大小写不敏感的子串匹配，不做归一化。"""
    k = str(kw or '').strip().lower()
    pool = all_rows()
    rows = []
    for r in pool:
        if cust and str(r.get('客户') or '') != cust:
            continue
        model = str(r.get('原文型号') or '')
        if k and k not in model.lower():
            continue
        if exclude_combo and str(r.get('组合套装') or '') == '是':
            continue
        rows.append(r)

    prices = [float(r['成交单价']) for r in rows
              if r.get('成交单价') not in (None, '')]
    dated = sorted([r for r in rows if r.get('成交日期')],
                   key=lambda x: str(x.get('成交日期') or ''))
    last = dated[-1] if dated else None
    stds = [float(r['官方标准价']) for r in rows
            if r.get('官方标准价') not in (None, '')]
    std = stds[0] if stds else None
    lo = min(prices) if prices else None
    hi = max(prices) if prices else None
    srcs = sorted(set(str(r.get('来源文件') or '') for r in rows if r.get('来源文件')))
    all_dates = sorted(str(r.get('成交日期') or '')[:10]
                       for r in pool if r.get('成交日期'))
    stats = {
        'count': len(rows), 'low': lo, 'high': hi,
        'last': (float(last['成交单价']) if last and last.get('成交单价') else None),
        'last_date': str(last.get('成交日期') or '')[:10] if last else '',
        'last_model': str(last.get('原文型号') or '') if last else '',
        'std': std,
        'dev': ((lo - std) / std * 100) if (lo is not None and std) else None,
        'source': srcs[-1] if srcs else '—',
        'as_of': all_dates[-1] if all_dates else '—',
        'total': len(pool),
    }
    rows.sort(key=lambda x: (str(x.get('客户') or ''), str(x.get('成交日期') or '')))
    return stats, rows


def format_report(cust, kw, stats, rows, limit=12):
    """纯中文文本，供小勾在微信里原样转发。"""
    if stats['count'] == 0:
        return ('没查到记录。\n客户：%s ｜ 关键词：%s\n'
                '换个更短的关键词试试（如 L3 / M4TD / 电池），'
                '或告诉我客户全名。' % (cust or '全部客户', kw or '不限'))
    title = '%s × 「%s」' % (cust or '全部客户', kw or '不限')
    out = ['📌 %s' % title,
           '历史最低价：%s' % money(stats['low']),
           '历史最高价：%s' % money(stats['high']),
           '最近一次：%s（%s）' % (money(stats['last']), stats['last_date'] or '日期不详'),
           '共 %d 笔成交 ｜ 官方标准价 %s' % (stats['count'], money(stats['std']))]
    if stats['dev'] is not None:
        out.append('最低价相对标准价：%s%.1f%%' %
                   ('+' if stats['dev'] > 0 else '', stats['dev']))
    out.append('')
    out.append('时间线：')
    low = stats['low']
    show_cust = not cust
    if show_cust:
        rows = sorted(rows, key=lambda x: (str(x.get('成交日期') or ''),
                                           str(x.get('客户') or '')))
    for r in rows[:limit]:
        d = str(r.get('成交日期') or '')[:10]
        m = str(r.get('原文型号') or '')
        p = float(r['成交单价']) if r.get('成交单价') not in (None, '') else None
        qty = r.get('数量')
        if isinstance(qty, (int, float)) and float(qty).is_integer():
            qty = int(qty)
        code = ' / '.join(str(x).strip() for x in
                          [r.get('PO') or '', r.get('PI') or ''] if str(x).strip())
        mark = ' ← 最低' if p is not None and low is not None and abs(p - low) < 0.005 else ''
        pack = r.get('每箱数量')
        tail = '（*%s 已折算单件）' % int(float(pack)) if pack and float(pack) > 1 else ''
        who = ('%-14s ' % str(r.get('客户') or '')[:14]) if show_cust else ''
        out.append('  %s  %s%-32s %11s  ×%-4s %s%s%s' %
                   (d, who, m[:32], money(p), qty if qty is not None else '—',
                    code or '—', tail, mark))
    if len(rows) > limit:
        out.append('  … 另有 %d 笔，关键词写具体些可缩小范围' % (len(rows) - limit))
    out.append('')
    out.append('数据源：CRM「客户历史成交价」表，更新至 %s，共 %d 行；源文件 %s'
               % (stats['as_of'], stats['total'], stats['source']))
    return '\n'.join(out)


if __name__ == '__main__':
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument('action', choices=['sync', 'query', 'list'])
    ap.add_argument('rest', nargs='*')
    a = ap.parse_args()
    if a.action == 'sync':
        ok, msg = sync(a.rest[0] if a.rest else None)
        print(('✅ ' if ok else '❌ ') + msg)
        sys.exit(0 if ok else 1)
    if a.action == 'list':
        print('客户：' + ' / '.join(customers()))
        sys.exit(0)
    cust = a.rest[0] if a.rest else None
    kw = a.rest[1] if len(a.rest) > 1 else ''
    cs = customers()
    resolved, cands, amb = resolve_customer(cust, cs) if cust else (None, cs, False)
    if cust and not resolved and not amb and not kw:
        kw, cust = cust, None        # 单参数不是客户名 → 当型号关键词
    elif resolved:
        cust = resolved
    st, rows = search(cust, kw)
    print(format_report(cust, kw, st, rows))
