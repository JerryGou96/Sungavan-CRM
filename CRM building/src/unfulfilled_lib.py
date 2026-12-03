# -*- coding: utf-8 -*-
"""未履约订单 —— 从最新《客户订单情况》Excel 解析 / 落库 / 刷新 / 查询。

设计口径（Jerry 2026-11-20 定）：
  - 主清单 = 各客户 sheet「订单欠数 > 0」的行（去重合并单元格造成的重复）。
    「订单欠数」本身已是**件数**，不再乘箱规。
  - 未履约状态 = 倒数第三页「订单欠数及美仓库存明细」右半：
      库存状态(I) / 发货后美仓剩余库存(K，负数=缺口) /
      大疆系统已采购未交(L) / 另一边采购未交(M) / 备注(N)。
    该表左半「客户待交货订单」与右半库存状态**逐行对应**（合并单元格
    展开后每行都带状态），所以按产品归类聚合待交订单行即可，无需硬编码。
  - 状态是**产品级汇总**（如静音桨缺口 598 = UAS 198 + 示例客户B 400），
    不是单笔订独立占，页面/CLI 都要注明。
  - 「倒数第三页」字段标该 PI 是否在待交订单清单里出现；未列的 3 笔老单
    状态留空并标「待确认」，不臆造。

表：未履约订单 `PGo4Y4n2WiFGh1UEpXgZbl`（第 14 张 / 13 字段 / 无 select）
只由本文件写，页面只读。订单 Excel 同步成功后自动 sync。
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

import dbx
import config

DB_ID = 'PGo4Y4n2WiFGh1UEpXgZbl'

EXCEL_GLOBS = config.EXCEL_GLOBS

CUSTOMER_ALIAS = json.load(open(os.path.join(
    config.PKG_DIR, 'config', 'customers.json'), encoding='utf-8'))['alias']

# 产品归类：客户 sheet 英文型号 与 倒数第三页中文产品名共用同一套关键词，
# 顺序敏感（越具体越靠前），命中第一个即返回。
PRODUCT_RULES = [
    ('抗结冰桨',   ['anti-lce', 'anti-ice', '抗结冰']),
    ('AL1',        ['al1']),
    ('TB65',       ['tb65']),
    ('电池套装',   ['battery kit', '电池套装']),
    ('背带',       ['carrying case strap', 'strap', '背带']),
    ('4TD RC PLUS 2', ['4td rc plus 2', 'rc plus 2']),
    ('D-RTK 3 基站', ['d-rtk', '多功能基站']),
    ('静音桨',     ['low-noise propellers', '静音桨', '静音螺旋桨']),
    ('M4系列电池', ['m4 series battery', 'matrice 4 series battery',
                   'm4系列电池', 'm4t电池', 'm4d系列电池']),
    ('M4E',        ['matrice 4e', 'm4e']),
]


def now_cst():
    return datetime.now(timezone(timedelta(hours=8)))


def latest_excel():
    hits = []
    for g in EXCEL_GLOBS:
        for f in glob.glob(g):
            if '模拟' in os.path.basename(f):
                continue
            hits.append(f)
    if not hits:
        raise RuntimeError('找不到《客户订单情况》Excel')
    return max(hits, key=os.path.getmtime)


def _s(v):
    return '' if v is None else str(v).strip()


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _grid(ws):
    """展开合并单元格后的二维值矩阵（0-based）。"""
    g = [[_s(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
         for r in range(1, ws.max_row + 1)]
    for m in ws.merged_cells.ranges:
        v = _s(ws.cell(m.min_row, m.min_col).value)
        for r in range(m.min_row, m.max_row + 1):
            for c in range(m.min_col, m.max_col + 1):
                g[r - 1][c - 1] = v
    return g


def classify(name):
    s = str(name or '').lower()
    for key, kws in PRODUCT_RULES:
        if any(k in s for k in kws):
            return key
    return ''


def _uniq(xs):
    out = []
    for x in xs:
        if x not in out:
            out.append(x)
    return out


def _fmt_qty(n):
    if n is None:
        return ''
    return ('%g' % n)


def parse_owed(wb):
    """各客户 sheet 中「订单欠数 > 0」的行 = 主清单。"""
    out, seen = [], set()
    for name in wb.sheetnames:
        ws = wb[name]
        g = _grid(ws)
        if not g:
            continue
        hdr = g[0]

        def ci(k):
            for i, h in enumerate(hdr):
                if k in h:
                    return i
            return None

        iPO, iPI, iProd, iQty, iShort, iRem = (
            ci('PO号'), ci('PI号'), ci('产品型号'), ci('订单数量'),
            ci('订单欠数'), ci('备注'))
        if iShort is None or iProd is None:
            continue                     # 不是客户明细 sheet
        for r in range(1, len(g)):
            row = g[r]
            sh = _num(row[iShort])
            prod = row[iProd]
            if not sh or sh <= 0 or not prod:
                continue
            po = row[iPO] if iPO is not None else ''
            pi = row[iPI] if iPI is not None else ''
            key = (name, po, pi, prod, sh)
            if key in seen:
                continue                 # 合并单元格展开造成的重复行
            seen.add(key)
            cust = CUSTOMER_ALIAS.get(name, name)
            out.append(dict(customer=cust, po=po, pi=pi, product=prod,
                            qty=row[iQty] if iQty is not None else '',
                            short=sh, remark=row[iRem] if iRem is not None else ''))
    return out


def parse_status(wb):
    """倒数第三页：按产品归类聚合状态，返回 (状态字典, 待交 PI 集合)。"""
    if '订单欠数及美仓库存明细' not in wb.sheetnames:
        return {}, set()
    g = _grid(wb['订单欠数及美仓库存明细'])
    pending, allrows = [], []
    for r in range(4, len(g)):          # 0-based；第 5 行起是数据
        row = g[r]
        if len(row) < 14:
            row = row + [''] * (14 - len(row))
        d = dict(pi=row[3], prod=row[4], owe=row[5],
                 inv_prod=row[7], status=row[8], inv_qty=row[9],
                 remain=row[10], dji=row[11], other=row[12], note=row[13])
        if row[1]:                      # B 列客户名称非空 = 待交货订单行
            pending.append(d)
        if row[7]:                      # H 列产品型号非空 = 库存明细行
            allrows.append(d)

    def agg(rows):
        by = {}
        for d in rows:
            k = classify(d['inv_prod'] or d['prod'])
            if not k:
                continue
            by.setdefault(k, []).append(d)
        res = {}
        for k, ds in by.items():
            states = _uniq([x['status'] for x in ds if x['status']])
            rems = _uniq([_num(x['remain']) for x in ds if _num(x['remain']) is not None])
            djis = _uniq([_num(x['dji']) for x in ds if _num(x['dji']) is not None])
            oths = _uniq([_num(x['other']) for x in ds if _num(x['other']) is not None])
            notes = _uniq([x['note'] for x in ds if x['note']])
            stock = ' / '.join(states) if states else '美仓无货'
            # 库存数量（J）：同产品多批次时累加，用于「在美仓 N」
            invs = [_num(x['inv_qty']) for x in ds if _num(x['inv_qty']) is not None]
            inv = sum(invs) if invs else None
            # 缺口 / 剩余 与 采购未交分列存，避免同一句话重复出现
            remain_parts = []
            if rems:
                for v in rems:
                    remain_parts.append(
                        ('发货后美仓剩余 %s' if v >= 0 else '发货后缺口 %s')
                        % _fmt_qty(abs(v)))
            purchase_parts = (
                ['大疆系统已采购未交 %s' % _fmt_qty(v) for v in djis] +
                ['另一边采购未交 %s' % _fmt_qty(v) for v in oths])
            res[k] = dict(stock=stock, inv=inv,
                          remain='；'.join(remain_parts),
                          purchase='；'.join(purchase_parts),
                          notes='；'.join(notes))
        return res

    by_pending = agg(pending)
    by_all = agg(allrows)
    # 待交订单行优先；没有的产品用全表库存概览兜底（如 M4E）
    status = dict(by_all)
    status.update(by_pending)
    pis = set(x['pi'] for x in pending if x['pi'])
    return status, pis


def build_rows(excel_path):
    """Excel → 待写入 properties map 列表。"""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    owed = parse_owed(wb)
    status, pending_pis = parse_status(wb)
    wb.close()

    batch = now_cst().strftime('%Y-%m-%d %H:%M')
    src = os.path.basename(excel_path)
    out = []
    for o in owed:
        key = classify(o['product'])
        st = status.get(key)
        listed = bool(o['pi'] and o['pi'] in pending_pis)
        stock, remain, purchase, notes = '', '', '', ''
        if listed and st:
            stock, remain = st['stock'], st['remain']
            purchase, notes = st['purchase'], st['notes']
        elif not listed:
            # 未列的 3 笔老单不臆造状态；产品级库存汇总不等于本单状态，
            # 放在页面/CLI 的「口径说明」里统一解释，不塞进单笔记录。
            notes = '倒数第三页未列此单，状态待确认'
        rec = {
            '客户': {'text': o['customer']},
            'PO': {'text': o['po'] or '—'},
            'PI': {'text': o['pi'] or '—'},
            '产品名称': {'text': o['product']},
            '未履约数量': {'number': o['short']},
            '库存状态': {'text': stock or '—'},
            '美仓剩余缺口': {'text': remain or '—'},
            '已采购未交': {'text': purchase or '—'},
            '状态备注': {'text': notes or '—'},
            '订单备注': {'text': o['remark'] or ''},
            '倒数第三页': {'text': '已列' if listed else '未列'},
            '来源文件': {'text': src},
            '批次': {'text': batch},
        }
        out.append(rec)
    return out


def _raw_rows():
    """分页拉全部记录（含 record_id）。资料库单页上限 200，必须翻页。"""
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
    ids = [x.get('record_id') for x in _raw_rows() if x.get('record_id')]
    return dbx.delete(DB_ID, ids, batch=50) if ids else 0


def sync(excel_path=None, min_rows=5):
    """全量重建未履约订单表（清旧写新）。返回 (ok, 消息)。"""
    excel_path = excel_path or latest_excel()
    if not os.path.isfile(excel_path):
        return False, '文件不存在：%s' % excel_path
    rows = build_rows(excel_path)
    if len(rows) < min_rows:
        return False, ('只解析出 %d 行（少于 %d），疑似 Excel 结构不对，已拒绝写库'
                       % (len(rows), min_rows))

    old = _raw_rows()
    backup = os.path.join(BASE, 'backup_unfulfilled_%s.json'
                          % now_cst().strftime('%Y%m%d_%H%M%S'))
    json.dump(old, open(backup, 'w', encoding='utf-8'), ensure_ascii=False)

    deleted = _purge_all()
    added = dbx.add(DB_ID, rows, batch=20)
    check = len(_raw_rows())
    if check != len(rows):
        return False, ('写入后回查 %d 行，预期 %d 行；已留存备份 %s'
                       % (check, len(rows), os.path.basename(backup)))
    total = sum(_num(r['未履约数量']['number']) or 0 for r in rows)
    custs = sorted(set(r['客户']['text'] for r in rows))
    missing = sum(1 for r in rows if r['倒数第三页']['text'] == '未列')
    return True, ('已刷新：%s ｜ %d 笔 / %.0f 件 / %d 家客户（清旧 %d / 写入 %d）｜'
                  '倒数第三页未列 %d 笔 ｜ 备份 %s'
                  % (os.path.basename(excel_path), check, total, len(custs),
                     deleted, added, missing, os.path.basename(backup)))


def customers():
    return sorted(set(str(r.get('客户') or '') for r in all_rows() if r.get('客户')))


def resolve_customer(text, custs=None):
    custs = custs or customers()
    s = str(text or '').strip().lower()
    if not s:
        return None, custs, False
    exact = [c for c in custs if c.lower() == s]
    if len(exact) == 1:
        return exact[0], custs, False
    hits = [c for c in custs if s in c.lower() or c.lower() in s]
    if len(hits) == 1:
        return hits[0], custs, False
    return None, (hits or custs), len(hits) > 1


def search(cust=None, kw='', only_missing=False):
    """返回 (stats, rows)。kw 对 PO / PI / 产品 / 状态做大小写不敏感子串匹配。"""
    k = str(kw or '').strip().lower()
    pool = all_rows()
    rows = []
    for r in pool:
        if cust and str(r.get('客户') or '') != cust:
            continue
        if only_missing and str(r.get('倒数第三页') or '') != '未列':
            continue
        blob = ' '.join(str(r.get(f) or '') for f in
                        ('PO', 'PI', '产品名称', '库存状态', '美仓剩余缺口',
                         '已采购未交', '状态备注', '订单备注')).lower()
        if k and k not in blob:
            continue
        rows.append(r)
    total_qty = sum(_num(r.get('未履约数量')) or 0 for r in rows)
    stats = {
        'count': len(rows), 'qty': total_qty,
        'custs': len(set(str(r.get('客户') or '') for r in rows)),
        'missing': sum(1 for r in rows if str(r.get('倒数第三页') or '') == '未列'),
        'total': len(pool),
        'as_of': max([str(r.get('批次') or '') for r in pool] or ['—']),
        'source': max([str(r.get('来源文件') or '') for r in pool] or ['—']),
    }
    rows.sort(key=lambda x: (str(x.get('客户') or ''), str(x.get('PI') or '')))
    return stats, rows


def fmt_state(r):
    parts = []
    for f in ('库存状态', '美仓剩余缺口', '已采购未交', '状态备注', '订单备注'):
        v = str(r.get(f) or '').strip()
        if v and v != '—':
            parts.append(v)
    return '；'.join(parts) or '—'


def format_report(cust, kw, stats, rows, limit=30):
    """纯中文文本，供小勾在微信里原样转发。"""
    if stats['count'] == 0:
        return ('没查到未履约订单。\n客户：%s ｜ 关键词：%s\n'
                '换个更短的关键词试试（如 AL1 / M4TD / 电池 / PI 号）。'
                % (cust or '全部客户', kw or '不限'))
    out = ['📌 未履约订单 · %s%s' % (cust or '全部客户',
                                ' × 「%s」' % kw if kw else ''),
           '共 %d 笔 / %.0f 件 ｜ %d 家客户 ｜ 倒数第三页未列 %d 笔'
           % (stats['count'], stats['qty'], stats['custs'], stats['missing']), '']
    for r in rows[:limit]:
        q = _num(r.get('未履约数量'))
        out.append('  %-15s PO %-10s PI %-20s %s 件' %
                   (str(r.get('客户') or '')[:15], str(r.get('PO') or '—'),
                    str(r.get('PI') or '—'), _fmt_qty(q)))
        out.append('      %s' % str(r.get('产品名称') or '')[:52])
        out.append('      状态：%s' % fmt_state(r))
    if len(rows) > limit:
        out.append('  … 另有 %d 笔，关键词写具体些可缩小范围' % (len(rows) - limit))
    out.append('')
    out.append('数据源：CRM「未履约订单」表，更新至 %s，共 %d 笔；源文件 %s'
               % (stats['as_of'], stats['total'], stats['source']))
    out.append('⚠️ 缺口 / 剩余 / 采购未交是产品级汇总，不是单笔订独立占。')
    return '\n'.join(out)


if __name__ == '__main__':
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument('action', choices=['sync', 'query', 'list', 'dry'])
    ap.add_argument('rest', nargs='*')
    a = ap.parse_args()
    if a.action == 'sync':
        ok, msg = sync(a.rest[0] if a.rest else None)
        print(('✅ ' if ok else '❌ ') + msg)
        sys.exit(0 if ok else 1)
    if a.action == 'dry':
        rows = build_rows(a.rest[0] if a.rest else latest_excel())
        print('解析 %d 行：' % len(rows))
        for r in rows:
            print('  %-15s %-10s %-20s %-46s %6g 件 | %s | %s' %
                  (r['客户']['text'], r['PO']['text'], r['PI']['text'],
                   r['产品名称']['text'][:46], r['未履约数量']['number'],
                   r['倒数第三页']['text'], r['库存状态']['text']))
        sys.exit(0)
    if a.action == 'list':
        print('客户：' + ' / '.join(customers()))
        sys.exit(0)
    cust = a.rest[0] if a.rest else None
    kw = a.rest[1] if len(a.rest) > 1 else ''
    cs = customers()
    resolved, cands, amb = resolve_customer(cust, cs) if cust else (None, cs, False)
    if cust and not resolved and not amb and not kw:
        kw, cust = cust, None        # 单参数不是客户名 → 当关键词
    elif resolved:
        cust = resolved
    st, rows = search(cust, kw)
    print(format_report(cust, kw, st, rows))
