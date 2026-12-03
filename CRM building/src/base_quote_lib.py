# -*- coding: utf-8 -*-
"""产品基准报价表（通用报价表 sZIhhk2Ygvup8aizFSxqG6）同步与查询。

权威源 = 腾讯文档《Drones报价表总表》
https://docs.qq.com/sheet/<your-file-id> （file_id <file_id>，工作表1 <sheet_id>）
列：A产品名 | B SKU | C EAN | D价格 | E最低售价 | F每箱数量 | G产品类别

⚠️ E 列「最低售价」是内部参考，按手册规定**绝不写入本表、绝不出现在任何客户物料**。
⚠️ 本表由 build_quote_image_v2.py 每次出图回写「常规售价 / MOQ / 更新日期」，
   本模块只补 SKU/EAN/产品类别/数据来源/备注 与腾讯文档新增的产品行，
   不删行、不清空价格、不改动 CRM 独有的历史补充行。
⚠️ 资料库查询单页上限 200 条，读取必须按 next_cursor 翻页。
"""

from __future__ import annotations

import datetime
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import dbx  # noqa: E402
import build_quote_image_v2 as BQ  # noqa: E402
import config

BASE = os.path.dirname(os.path.abspath(__file__))
DB_ID = 'sZIhhk2Ygvup8aizFSxqG6'
TDOC_URL = config.TDOC_URL
SRC_TDOC = '本地报价基准价 CSV'
SRC_CRM = 'CRM 历史补充（腾讯文档未收录）'

# 新增字段（幂等；text 类型，避开 select 改选项会清空整列的坑）
EXTRA_FIELDS = [
    ('SKU', {'text': {}}),
    ('EAN', {'text': {}}),
    ('产品类别', {'text': {}}),
    ('数据来源', {'text': {}}),
    ('备注', {'text': {}}),
]


def now_cst():
    return datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8)))


def _raw_rows():
    """分页拉取全部原始记录（含 record_id）。"""
    out, cursor = [], None
    for _ in range(20):
        p = {'database_id': DB_ID, 'page_size': 500}
        if cursor:
            p['start_cursor'] = cursor
        r = dbx.call('query_database_record', p)
        out.extend(r.get('results') or [])
        if not r.get('has_more') or not r.get('next_cursor'):
            break
        cursor = r.get('next_cursor')
    return out


def all_rows():
    """平铺 properties 的全部行（含 record_id）。"""
    return [dict((r.get('properties') or r), record_id=r.get('record_id')) for r in _raw_rows()]


def ensure_fields():
    """检查并补齐新增字段，返回新加的字段名列表（幂等）。"""
    props = [r.get('properties') or r for r in _raw_rows()]
    existing = set()
    for p in props:
        existing |= set(p.keys())
    added = []
    for name, cfg in EXTRA_FIELDS:
        if name in existing or any(name in p for p in props):
            continue
        try:
            dbx.call('add_database_field',
                     {'database_id': DB_ID, 'property': {'name': name, 'config': cfg}})
            added.append(name)
        except Exception as e:
            # 字段已存在时服务端报错文案不统一，视为幂等成功
            print('  ensure_fields: %s 跳过（%s）' % (name, str(e)[:100]))
    return added


def _num(v):
    try:
        return float(str(v).replace(',', '').replace('$', '').strip())
    except (TypeError, ValueError):
        return None


def _text(v):
    return {'text': str(v or '')}


def sync():
    """从腾讯文档刷新基准报价表。返回 (ok, 消息)。"""
    tdoc = BQ.fetch_price_sheet()
    if len(tdoc) < int(os.environ.get('CRM_MIN_QUOTE_ROWS', '1')):
        return False, '报价源只解析出 %d 条（低于 CRM_MIN_QUOTE_ROWS），疑似读取异常，已拒绝写库' % len(tdoc)

    raw = _raw_rows()
    backup = os.path.join(BASE, 'backup_base_quote_%s.json'
                         % now_cst().strftime('%Y%m%d_%H%M%S'))
    json.dump(raw, open(backup, 'w', encoding='utf-8'), ensure_ascii=False)

    byname = {}
    for r in raw:
        p = r.get('properties') or r
        byname[str(p.get('产品名') or '').strip()] = (r.get('record_id'), p)

    tnames = {t['name'].strip() for t in tdoc}
    today = now_cst().strftime('%Y-%m-%d')
    patches, adds = [], []
    stat = {'new': 0, 'updated': 0, 'nopric': 0, 'crm_only': 0}

    for t in tdoc:
        name = t['name'].strip()
        price = _num(t['price'])
        carton = _num(t['carton'])
        miss = '官方未定价，需补价' if price is None else ''
        if price is None:
            stat['nopric'] += 1
        base = {
            'SKU': _text(t['sku']),
            'EAN': _text(t['ean']),
            '产品类别': _text(t['cat']),
            '数据来源': _text(SRC_TDOC),
            '备注': _text(miss),
        }

        if name not in byname:
            rec = {'产品名': _text(name), **base,
                   '更新日期': {'date': today}}
            if price is not None:
                rec['常规售价'] = {'currency': round(price, 2)}
            if carton is not None:
                rec['MOQ'] = {'number': int(carton)}
            adds.append(rec)
            stat['new'] += 1
            continue

        rid, cur = byname[name]
        props = {}
        # 只在值不同时写，避免无意义的时间戳变更
        for key, val in base.items():
            newval = next(iter(val.values()))
            if str(cur.get(key) or '') != str(newval or ''):
                props[key] = val
        # 价格 / 箱规以腾讯文档为准（与出图脚本回写口径一致）
        if price is not None:
            old = _num(cur.get('常规售价'))
            if old is None or abs(old - price) > 0.005:
                props['常规售价'] = {'currency': round(price, 2)}
        if carton is not None:
            old = _num(cur.get('MOQ'))
            if old is None or int(old) != int(carton):
                props['MOQ'] = {'number': int(carton)}
        if props:
            props['更新日期'] = {'date': today}
            patches.append({'record_id': rid, 'properties': props})
            stat['updated'] += 1

    # CRM 独有行（腾讯文档未收录）：保留原值，只标来源，绝不删
    for name, (rid, cur) in byname.items():
        if name in tnames or not name:
            continue
        props = {}
        want = {
            '数据来源': SRC_CRM,
            '备注': '腾讯文档未收录，价格为 CRM 历史补充值',
            '产品类别': str(cur.get('产品类别') or '') or '未分类',
        }
        for key, val in want.items():
            if str(cur.get(key) or '') != val:
                props[key] = _text(val)
        if props:
            patches.append({'record_id': rid, 'properties': props})
        stat['crm_only'] += 1

    ok_up = dbx.update(DB_ID, patches, batch=20) if patches else 0
    ok_add = dbx.add(DB_ID, adds, batch=20) if adds else 0
    check = all_rows()
    if len(check) != len(raw) + len(adds):
        return False, ('回查 %d 行，预期 %d 行；备份 %s'
                       % (len(check), len(raw) + len(adds), os.path.basename(backup)))

    return True, ('已刷新 %s ｜ 产品 %d 条（新增 %d / 更新 %d / 腾讯未收录保留 %d）'
                  '｜ 官方未定价 %d 条 ｜ 写入成功 更新%d 新增%d ｜ 备份 %s'
                  % (SRC_TDOC, len(check), stat['new'], stat['updated'],
                     stat['crm_only'], stat['nopric'], ok_up, ok_add,
                     os.path.basename(backup)))


# 中文俗称 → 官方英文名里的词根（腾讯文档产品名全是英文，中文要能搜到）
ZH_HINTS = {
    '电池': 'battery', '背带': 'strap', '桨': 'propeller', '螺旋桨': 'propeller',
    '充电': 'charging', '管家': 'hub', '遥控': 'rc plus', '云台': 'gimbal',
    '喊话': 'speaker', '扬声器': 'speaker', '探照': 'spotlight', '照明': 'spotlight',
    '基站': 'station', '中继': 'relay', '飞机': 'drone', '机身': 'drone',
    '套装': 'kit', '配件包': 'accessory kit', '配件': 'accessory',
    '图传': 'transmission', '天线': 'antenna', '保护罩': 'cover',
    '电池箱': 'battery station', '电池站': 'battery station',
}


def match_terms(kw):
    """把关键词展开成可匹配的英文词根 + 别名对应官方名。"""
    k = str(kw or '').strip().lower()
    terms = [k] if k else []
    terms += [en.lower() for zh, en in ZH_HINTS.items() if zh in k]
    terms += [v.lower() for key, v in BQ.ALIAS.items() if k and k in key.lower()]
    return [t for t in dict.fromkeys(terms) if t]


def search(kw='', only_missing=False):
    """按产品名 / SKU / EAN / 中文俗称检索，返回匹配行（平铺值）。"""
    terms = match_terms(kw)
    out = []
    for r in all_rows():
        blob = ' '.join(str(r.get(f) or '') for f in
                        ('产品名', 'SKU', 'EAN', '产品类别')).lower()
        if terms and not any(t in blob for t in terms):
            continue
        if only_missing and r.get('常规售价') not in (None, ''):
            continue
        out.append(r)
    return sorted(out, key=lambda x: (str(x.get('产品类别') or ''),
                                      str(x.get('产品名') or '')))


def money(v):
    try:
        return '$%s' % format(float(v), ',.2f')
    except (TypeError, ValueError):
        return '—'


def format_search(kw='', limit=40):
    rows = search(kw)
    if not rows:
        return '没有匹配的产品。换个关键词（产品名 / SKU / 型号简称）试试。'
    lines = ['共 %d 个产品 ｜ 数据源 %s' % (len(rows), SRC_TDOC), '']
    for r in rows[:limit]:
        lines.append('%-52s %-20s 基准价 %12s ｜ 每箱 %-3s ｜ %s%s' % (
            str(r.get('产品名') or '')[:52],
            str(r.get('SKU') or '—')[:20],
            money(r.get('常规售价')),
            str(r.get('MOQ') or '—'),
            str(r.get('产品类别') or '—'),
            ('  ⚠ ' + str(r.get('备注'))) if r.get('备注') else ''))
    if len(rows) > limit:
        lines.append('  … 另有 %d 个，关键词写具体些' % (len(rows) - limit))
    lines.append('')
    lines.append('注：最低售价为内部参考，按规则未收录；「每箱」= 每箱件数（原 MOQ 字段）。')
    return '\n'.join(lines)


def main():
    cmd = sys.argv[1] if len(sys.argv) > 1 else ''
    if cmd == 'sync':
        ok, msg = sync()
        print(('✅ ' if ok else '❌ ') + msg)
        sys.exit(0 if ok else 1)
    elif cmd in ('query', 'q', ''):
        kw = sys.argv[2] if len(sys.argv) > 2 else ''
        print(format_search(kw))
    elif cmd == 'fields':
        print('新增字段:', ensure_fields() or '（已齐全）')
    else:
        print(__doc__)


if __name__ == '__main__':
    main()
