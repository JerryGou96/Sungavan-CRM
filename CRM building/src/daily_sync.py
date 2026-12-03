# -*- coding: utf-8 -*-
"""每日同步：解析后端同事的 Excel 报表 → 增量更新 CRM 的 5 张业务表 → 写同步日志。

用法：
    python daily_sync.py <Excel路径>            # dry-run，只报差异不写入
    python daily_sync.py <Excel路径> --apply    # 实际写入

安全设计（基于 2026-10-27 真实踩坑）：
  1. 绝不 update 任何 select 字段（更新 select options 会清空该列已有值）。
     新记录需写 select 时，先校验值在现行 options 内，不在则跳过并报告。
  2. 库存旧行不删除，快照中消失的行把数量置 0 并留备注（可逆）。
  3. 业务键未命中即 upsert，天然幂等，重跑同一份文件应输出 0 新增 0 变更。
"""
import csv, datetime, json, os, re, subprocess, sys
from collections import OrderedDict

import openpyxl

import sku_lib   # 2026-11-23：库存行按产品型号自动带 SKU（源 = 通用报价表）
import config
import dbx

# 本地版不再依赖 WorkBuddy 插件目录
BASE = config.OUTPUT_DIR

IDS = {
    'cust': 'mAieGRu9CJg5tFtnDDZpxF',
    'ord': 'pmbpu6H9ZTEOasM7J80G2C',
    'pay': 'TeGqPobi3s1st7GoF3PeBY',
    'inv': 'MBjGrKW7bzSzgA8xtPrtN9',
    'prc': 'H12PKOWDKYUftu2Nn8DT6M',
    'sync': '1aFO35ueh09KWblR7yaYgC',
}

XL_BASE = datetime.date(1899, 12, 30)
# 统一按北京时间取日期/时间戳（本机是 PST，直接 now() 会差一天，2026-11-02 修）
_CST = datetime.timezone(datetime.timedelta(hours=8))
TODAY = datetime.datetime.now(_CST).date().isoformat()
# 精确到时分的时间戳：库存行要能看到「最近更新时间」，不只是日期
NOW = datetime.datetime.now(_CST).strftime('%Y-%m-%d %H:%M')

WITH_STAMP = False  # True 时才写「仅刷新更新日期」的库存行（--with-stamp）
# 源文件 basename，在 main() 里解析后填入，库存行据此追溯「依据哪个文件更新」
SRC_NAME = ''

_CUST_CFG = json.load(open(os.path.join(config.PKG_DIR, 'config',
                                       'customers.json'), encoding='utf-8'))
CUSTOMER_SHEETS = _CUST_CFG['customer_sheets']
# 2026-10-30 Jerry 定：库存只认「美仓订单外库存」这一个 sheet。
# 「订单欠数及美仓库存明细」没有任何有效信息，不再读取，也不再产生「美仓-订单内」记录。
INV_SHEET = '美仓订单外库存'
INV_WAREHOUSE = '美仓-订单外'

CUST_ALIAS = _CUST_CFG['alias']

HDR_MAP = {
    '日期': 'date', '订单日期': 'date', '客户': 'cust', 'PO号': 'po', 'PI号': 'pi',
    '产品型号': 'model', '订单数量': 'qty', '销售单价（美元）': 'price', '金额  （美元）': 'amt',
    '金额（美元）': 'amt', '是否回款': 'paid', '发货数量': 'shipped', '物流公司': 'logi',
    '追踪号': 'track', '物流信息': 'trackurl', '是否签收': 'signed', '订单欠数': 'owe', '备注': 'note',
}

INV_MAP = {'发货编号': 'ship_no', '产品编号': 'sku', '产品型号': 'model',
           '状态': 'state', '库存数量': 'qty', '箱数': 'qty', '剩余可售': 'left', '备注': 'note'}


def run(args):
    """本地版：把 database/*.py 的 CLI 调用转发到 dbx，保持 .stdout JSON 契约。"""
    import types
    if not args or 'database/' not in args[0]:
        return subprocess.run(['python3'] + args, capture_output=True, text=True)
    tool = args[0].split('database/')[-1].replace('.py', '')
    kv = {}
    for i in range(1, len(args) - 1, 2):
        if args[i].startswith('--'):
            kv[args[i][2:].replace('-', '_')] = args[i + 1]
    payload = {'database_id': kv.get('database_id')}
    if 'page_size' in kv:
        payload['page_size'] = int(kv['page_size'])
    if 'records' in kv:
        payload['records'] = json.loads(kv['records'])
    if tool == 'get_database_schema':
        payload = {'database_id': kv.get('database_id')}
        res = {'properties': dbx.schema(kv.get('database_id'))}
    else:
        res = dbx.call(tool, payload)
    return types.SimpleNamespace(stdout=json.dumps(res, ensure_ascii=False),
                                 stderr='', returncode=0)


def fetch(dbid):
    r = run(['database/query_database_record.py', '--database-id', dbid, '--page-size', '500'])
    try:
        return json.loads(r.stdout).get('results', [])
    except Exception:
        return []


def schema_of(dbid):
    r = run(['database/get_database_schema.py', '--database-id', dbid])
    try:
        return json.loads(r.stdout).get('properties', [])
    except Exception:
        return []


def d10(v):
    """统一日期为 YYYY-MM-DD"""
    return (v or '')[:10]


def s(v):
    return '' if v is None else str(v).strip()


def num(v):
    if v is None or v == '':
        return 0.0
    try:
        return float(str(v).replace(',', '').replace('$', ''))
    except Exception:
        return 0.0


def to_date(v):
    if v is None or v == '':
        return ''
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime('%Y-%m-%d')
    try:
        n = int(float(v))
        if 40000 < n < 60000:
            return (XL_BASE + datetime.timedelta(days=n)).strftime('%Y-%m-%d')
    except Exception:
        pass
    return s(v)


def norm_cust(c):
    c = s(c)
    key = c.lower().replace('（', '(').replace('）', ')').strip()
    key = re.sub(r'\s*\(.*?\)\s*$', '', key).strip()
    if key in CUST_ALIAS:
        return CUST_ALIAS[key]
    for k, v in CUST_ALIAS.items():
        if key.startswith(k):
            return v
    return c


def unit_price(model, price):
    """型号里带 *N 的整包价折算成单件价"""
    m = re.search(r'[*xX×]\s*(\d+)', model or '')
    if m:
        q = int(m.group(1))
        if q > 1:
            return round(price / q, 2), q
    return price, 1


# ---------------------------------------------------------------- 解析

def parse_orders(wb):
    lines = []
    for name in CUSTOMER_SHEETS:
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        it = ws.iter_rows(values_only=True)
        header = next(it)
        cols = {}
        for i, h in enumerate(header):
            k = HDR_MAP.get(s(h))
            if k:
                cols[k] = i
        last_date, last_cust, last_po, last_pi = '', '', '', ''
        for r in it:
            rec = {k: (r[i] if i < len(r) else None) for k, i in cols.items()}
            model, qty, amt = s(rec.get('model')), num(rec.get('qty')), num(rec.get('amt'))
            if not model and qty == 0 and amt == 0 and num(rec.get('shipped')) == 0:
                continue
            d = s(rec.get('date'))
            if d:
                last_date = to_date(rec.get('date'))
            c = s(rec.get('cust'))
            if c:
                last_cust = norm_cust(c)
            po = s(rec.get('po'))
            if po and po.lower() != 'nan':
                last_po = po
            pi = s(rec.get('pi'))
            if pi:
                last_pi = pi
            if not model and amt == 0 and qty == 0:
                continue
            lines.append({'cust': last_cust, 'date': last_date, 'po': last_po, 'pi': last_pi,
                          'model': model, 'qty': qty, 'price': num(rec.get('price')), 'amt': amt,
                          'paid': s(rec.get('paid')), 'shipped': num(rec.get('shipped')),
                          'logi': s(rec.get('logi')), 'signed': s(rec.get('signed')),
                          'track': s(rec.get('track')), 'trackurl': s(rec.get('trackurl')),
                          'owe': num(rec.get('owe')), 'note': s(rec.get('note'))})

    groups = OrderedDict()
    for l in lines:
        groups.setdefault((l['cust'], l['date'], l['pi'], l['po']), []).append(l)

    orders = []
    for (cust, date, pi, po), ls in groups.items():
        amt = round(sum(l['amt'] for l in ls), 2)
        models = []
        for l in ls:
            if l['model'] and l['model'] not in models:
                models.append(l['model'])
        qty = sum(l['qty'] for l in ls)
        shipped = sum(l['shipped'] for l in ls)
        owe = sum(l['owe'] for l in ls)
        flags = [l['paid'] for l in ls if l['paid']]
        # 订单状态：按发货进度推导，不能只看「订单欠数」
        # （10-27 报表里多笔订单欠数已清零，但货没发完，只看欠数会误判成「跟进中」）
        if qty <= 0:
            status = '待发货'  # 「跟进中」不在订单表 select 选项内，写不进去
        elif shipped <= 0:
            status = '待发货'
        elif owe > 0:
            status = '部分发货'
        elif shipped >= qty:
            status = '已发货'
        else:
            status = '部分发货'
        if not flags:
            pay = '未回款'
        elif all(('是' in f or '已付款' in f) and '待' not in f for f in flags):
            pay = '已回款'
        elif any('待' in f or '是' in f for f in flags):
            pay = '部分回款'
        else:
            pay = '未回款'
        orders.append({
            'PO': po, 'PI编号': pi, '客户': cust, '产品型号': ' + '.join(models),
            '订单数量': int(qty) if qty else '', '订单金额': amt, '签约日期': date,
            '订单状态': status, '回款状态': pay, '已发货数量': int(shipped) if shipped else '',
            '欠数': int(owe) if owe else '', '物流': '/'.join(sorted({l['logi'] for l in ls if l['logi']})),
            '追踪号': ' | '.join([l['track'] for l in ls if l['track']]),
            '物流信息': ' | '.join([l['trackurl'] for l in ls if l['trackurl']]),
            '是否签收': '/'.join(sorted({l['signed'] for l in ls if l['signed']})),
            '备注': ' | '.join([l['note'] for l in ls if l['note']]),
            '_flags': ' | '.join(flags),
        })
    return lines, orders


def derive_payments(orders):
    pays = []
    for o in orders:
        raw = o['_flags']
        if not raw:
            continue
        link = o['PI编号'] or o['PO'] or (o['客户'] + ' ' + o['签约日期'])
        if '已付款' in raw or '+' in raw:
            seg = raw.split('，')[0] if '已付款' in raw else raw
            amt = sum(float(x) for x in re.findall(r'\d+(?:\.\d+)?', seg)) if '已付款' in raw else o['订单金额']
            pays.append({'关联订单': link, '客户': o['客户'], '回款金额': round(amt, 2),
                         '订单金额': o['订单金额'], '状态': '部分回款' if '待' in raw else '已回款',
                         '备注': raw})
        elif '是' in raw:
            pays.append({'关联订单': link, '客户': o['客户'], '回款金额': o['订单金额'],
                         '订单金额': o['订单金额'], '状态': '已回款', '备注': ''})
    return pays


def derive_prices(lines):
    pm = OrderedDict()
    for l in lines:
        if not l['model'] or not l['price']:
            continue
        pm.setdefault((l['model'].strip(), l['cust']), []).append((l['date'], l['price']))
    out = []
    for (model, cust), arr in pm.items():
        arr.sort()
        unit, pack = unit_price(model, arr[-1][1])
        lows = [unit_price(model, p)[0] for _, p in arr]
        out.append({'产品型号': model, '客户': cust, '客户单价': unit,
                    '最近成交日': arr[-1][0], '历史最低价': min(lows), '历史最高价': max(lows),
                    '成交次数': len(arr), '_pack': pack})
    return out


def sheet_layout(ws):
    """以「发货编号」列为锚点定位库存各列。

    库存 sheet 列序：发货编号(+0) 产品型号(+1) 状态(+2) 库存数量/箱数(+3) 余量(+4)。
    必须以「发货编号」为锚点定位（不能用表头同名查找，历史上有左右双栏的 sheet 会命中错误栏）。
    备注列取名 发货编号右侧第一个叫「备注」的列。
    """
    rows = list(ws.iter_rows(values_only=True))
    for r in rows[:6]:
        cells = [s(c) for c in r]
        if '发货编号' not in cells:
            continue
        i = cells.index('发货编号')
        note = None
        for j in range(i + 1, len(cells)):
            if cells[j] == '备注':
                note = j
                break
        return {'anchor': i, 'start': r, 'rows': rows, 'note': note}
    return None


def parse_inventory(wb):
    """只读「美仓订单外库存」一个 sheet（2026-10-30 Jerry 定）。

    「订单欠数及美仓库存明细」不再读取：没有任何有效信息，且会造成同一批次
    在两个 sheet 各存一条、按型号聚合时数量翻倍的问题。
    """
    inv = []
    if INV_SHEET not in wb.sheetnames:
        print('  ⚠️ 找不到库存 sheet「%s」，库存本次不更新（现有 sheet: %s）'
              % (INV_SHEET, ' / '.join(wb.sheetnames)))
        return inv
    lay = sheet_layout(wb[INV_SHEET])
    if not lay:
        print('  ⚠️ 库存表 %s 找不到「发货编号」列，已跳过（结构可能变更）' % INV_SHEET)
        return inv
    i, note_col = lay['anchor'], lay['note']
    started = False
    for r in lay['rows']:
        cells = [s(c) for c in r]
        if not started:
            if '发货编号' in cells:
                started = True
            continue
        ship = cells[i] if len(cells) > i else ''
        model = cells[i + 1] if len(cells) > i + 1 else ''
        if not ship and not model:
            continue
        inv.append({'发货编号': ship, '产品型号': model,
                    'SKU': sku_lib.lookup(model),
                    '库存状态': (cells[i + 2] if len(cells) > i + 2 else '') or '在美仓',
                    '库存数量': num(cells[i + 3] if len(cells) > i + 3 else ''),
                    '仓库': INV_WAREHOUSE,
                    '剩余可售': num(cells[i + 4] if len(cells) > i + 4 else ''),
                    '备注': (s(r[note_col]) if note_col is not None and note_col < len(r) else '')})
    return [x for x in inv if x['产品型号'] or x['发货编号']]


# ---------------------------------------------------------------- 主流程

def main():
    global WITH_STAMP
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    apply = '--apply' in sys.argv
    WITH_STAMP = '--with-stamp' in sys.argv
    # 报表含全部历史订单，每次只需关注最新的若干笔。
    # --recent N 按签约日期倒序只保留最近 N 笔订单做比对（默认 40）；--all 关闭该过滤。
    recent_n = 40
    all_mode = '--all' in sys.argv
    for i, a in enumerate(sys.argv):
        if a == '--recent' and i + 1 < len(sys.argv):
            try:
                recent_n = int(sys.argv[i + 1])
            except ValueError:
                pass
    if all_mode:
        recent_n = None
    if not args:
        print('用法: python daily_sync.py <Excel路径> [--apply] [--recent N] [--all]')
        return
    src = args[0]
    if not os.path.exists(src):
        print('文件不存在:', src)
        return
    # 记录本次同步的来源文件名，写入库存行的「来源文件」列
    global SRC_NAME
    SRC_NAME = os.path.basename(src)

    print('=' * 72)
    print('源文件: %s' % os.path.basename(src))
    print('模式  : %s' % ('写入' if apply else 'DRY-RUN（不写入）'))
    print('范围  : %s' % ('全部订单' if recent_n is None else '最近 %d 笔订单（按签约日期倒序）' % recent_n))
    print('=' * 72)

    wb = openpyxl.load_workbook(src, data_only=True)
    lines, orders = parse_orders(wb)
    # 只算窗口键，不在过滤阶段丢弃 orders：CRM 里还没有的新单无论日期新旧都要录入
    keep_keys = None
    if recent_n is not None:
        by_date = sorted(orders, key=lambda o: (o['签约日期'] or ''), reverse=True)
        keep_keys = {(o['客户'], o['签约日期'], o['PI编号'], o['PO']) for o in by_date[:recent_n]}
    pays = derive_payments(orders)
    prices = derive_prices(lines)
    invs = parse_inventory(wb)
    new_custs = sorted({o['客户'] for o in orders if o['客户']} |
                       {i for i in {p['客户'] for p in pays} if i})
    print('\n解析结果: 订单 %d 笔 / 回款 %d 笔 / 报价 %d 条 / 库存快照 %d 条 / 涉及客户 %d 家'
          % (len(orders), len(pays), len(prices), len(invs), len(new_custs)))

    cur = {k: fetch(v) for k, v in IDS.items() if k != 'sync'}
    opts = {}
    for k, dbid in [('ord', IDS['ord']), ('pay', IDS['pay']), ('inv', IDS['inv']), ('prc', IDS['prc'])]:
        for p in schema_of(dbid):
            if p.get('type') in ('select', 'multi_select'):
                opts.setdefault(k, {})[p['name']] = [o['text'] for o in p.get('config', {}).get('options', [])]

    def opt_ok(tbl, field, val):
        return val in opts.get(tbl, {}).get(field, [])

    # ---- 客户：新客户名需给出保存建议，但绝不自动改 select options
    known_cust = {r.get('客户名称') for r in cur['cust']}
    cust_new = [c for c in new_custs if c and c not in known_cust]
    missing_cust = sorted({o['客户'] for o in orders
                           if o['客户'] and not opt_ok('ord', '关联客户', o['客户'])})

    # ---- 订单
    ex_key = lambda r: (r.get('关联客户'), d10(r.get('签约日期')),
                        s(r.get('PI编号')), s(r.get('PO')))
    exist = {ex_key(r): r for r in cur['ord']}
    ord_add, ord_upd = [], []
    ord_state_only = []   # 仅 select 状态变化、无法自动写入的（只报告）
    skipped_old = 0       # 已存在且不在 recent 窗口内、跳过比对的老订单
    for o in orders:
        props = {'PO': {'text': o['PO']}, 'PI编号': {'text': o['PI编号']},
                 '关联客户': {'select': o['客户']}, '产品型号': {'text': o['产品型号']},
                 '订单数量': {'number': o['订单数量'] or None},
                 '订单金额': {'currency': o['订单金额']},
                 '签约日期': {'date': o['签约日期'] or None},
                 '订单状态': {'select': o['订单状态']}, '回款状态': {'select': o['回款状态']},
                 '已发货数量': {'number': o['已发货数量'] or None},
                 '欠数': {'number': o['欠数'] or None},
                 '物流': {'text': o['物流']}, '备注': {'text': o['备注']},
                 '追踪号': {'text': o.get('追踪号', '')},
                 '物流信息': {'text': o.get('物流信息', '')},
                 '是否签收': {'text': o.get('是否签收', '')},
                 '最后更新时间': {'text': NOW}}
        r = exist.get((o['客户'], o['签约日期'], o['PI编号'], o['PO']))
        # 已存在但不在 recent 窗口内的老订单：跳过比对（报表含全部历史，没必要每次都过一遍）
        if r and keep_keys is not None and \
                (o['客户'], o['签约日期'], o['PI编号'], o['PO']) not in keep_keys:
            skipped_old += 1
            continue
        if not r:
            if not opt_ok('ord', '关联客户', o['客户']):
                continue
            ord_add.append(props)
            continue
        diff = {}
        oldmap = {}   # 注意：不要叫 oldv，下面 select 状态循环里 oldv 被复用了
        for f in ('产品型号',  '订单数量', '订单金额', '已发货数量', '欠数', '物流', '备注',
                  '追踪号', '物流信息', '是否签收'):
            nv = o.get(f, '')
            ov = r.get(f)
            if f == '订单金额':
                same = abs(num(ov) - num(nv)) < 0.01
            elif isinstance(nv, (int, float)) or isinstance(ov, (int, float)):
                same = num(ov) == num(nv)
            else:
                same = s(ov) == s(nv)
            if not same:
                key = '订单金额' if f == '订单金额' else f
                diff[key] = {'currency': nv} if f == '订单金额' else (
                    {'number': nv} if isinstance(nv, (int, float)) else {'text': nv})
                oldmap[key] = ov
        st_diff = []
        # 2026-10-29 实测验证：更新「记录的 select 值」（值本身已存在于选项列表）是安全的，
        # 不会清空整列 —— 危险的是改「选项列表」本身（add/remove option），那是另一回事。
        # 所以订单状态 / 回款状态可以自动同步，前提是新值已在现有选项内。
        for fld, newv in (('订单状态', o['订单状态']), ('回款状态', o['回款状态'])):
            oldv = s(r.get(fld))
            if oldv == newv:
                continue
            if opt_ok('ord', fld, newv):
                diff[fld] = {'select': newv}
                st_diff.append('%s %s→%s' % (fld, oldv, newv))
            else:
                st_diff.append('%s %s→%s【选项不存在，需人工】' % (fld, oldv, newv))
        if diff:
            diff['最后更新时间'] = {'text': NOW}
            ord_upd.append({'record_id': r['record_id'], 'properties': diff,
                            '_sel': st_diff, '_oldv': oldmap,
                            '_who': '%s %s' % (o['客户'], o['PO'] or o['PI编号'] or o['签约日期'])})
        elif st_diff:
            ord_state_only.append({'_sel': st_diff,
                                   '_who': '%s %s' % (o['客户'], o['PO'] or o['PI编号'] or o['签约日期'])})

    # ---- 回款
    pay_key = lambda x: (s(x.get('客户')), s(x.get('关联订单')), round(num(x.get('回款金额')), 2))
    pay_exist = {pay_key(r): r for r in cur['pay']}
    pay_add = []
    for p in pays:
        if pay_key(p) in pay_exist:
            continue
        if not opt_ok('pay', '客户', p['客户']):
            continue
        pay_add.append({'关联订单': {'text': p['关联订单']}, '客户': {'select': p['客户']},
                        '回款金额': {'currency': p['回款金额']}, '订单金额': {'currency': p['订单金额']},
                        '状态': {'select': p['状态']}, '备注': {'text': p['备注']},
                        '最后更新时间': {'text': NOW}})

    # ---- 库存：快照 upsert，消失的行置 0（不删除）
    inv_exist = {}
    for r in cur['inv']:
        inv_exist[(s(r.get('发货编号')), s(r.get('产品型号')), s(r.get('仓库')))] = r
    inv_add, inv_upd, inv_gone = [], [], []
    seen = set()
    for iv in invs:
        k = (iv['发货编号'], iv['产品型号'], iv['仓库'])
        seen.add(k)
        r = inv_exist.get(k)
        if not r:
            if not opt_ok('inv', '仓库', iv['仓库']):
                continue
            inv_add.append({'发货编号': {'text': iv['发货编号']}, '产品型号': {'text': iv['产品型号']},
                            'SKU': {'text': iv.get('SKU', '')},
                            '库存状态': {'text': iv['库存状态']}, '库存数量': {'number': iv['库存数量']},
                            '仓库': {'select': iv['仓库']}, '剩余可售': {'number': iv['剩余可售']},
                            '更新日期': {'date': TODAY},
                            '最近更新时间': {'text': NOW}, '来源文件': {'text': SRC_NAME},
                            '备注': {'text': iv['备注']}})
            continue
        diff = {}
        if num(r.get('库存数量')) != iv['库存数量']:
            diff['库存数量'] = {'number': iv['库存数量']}
        if num(r.get('剩余可售')) != iv['剩余可售']:
            diff['剩余可售'] = {'number': iv['剩余可售']}
        if s(r.get('库存状态')) != s(iv['库存状态']):
            diff['库存状态'] = {'text': iv['库存状态']}
        # SKU 由通用报价表派生（2026-11-23）：只在查到值时写入，
        # 绝不因为源数据暂时缺 SKU 就把已填好的值清空。
        if iv.get('SKU') and s(r.get('SKU')) != s(iv['SKU']):
            diff['SKU'] = {'text': iv['SKU']}
        if d10(r.get('更新日期')) != TODAY:
            diff['更新日期'] = {'date': TODAY}
        # 任何实质变动都刷新「最近更新时间 + 来源文件」，便于追溯这行数据是哪次、哪个文件改的
        if set(diff) - {'更新日期'}:
            diff['最近更新时间'] = {'text': NOW}
            diff['来源文件'] = {'text': SRC_NAME}
        # 性能优化（2026-10-29）：数量/状态都没变、只刷新更新日期的行默认跳过，
        # 否则每次同步要白写 ~100 条，整轮耗时长达十几分钟。
        # 需要强制刷新全部时间戳时加 --with-stamp。
        if set(diff) == {'更新日期'} and not WITH_STAMP:
            continue
        if diff:
            inv_upd.append({'record_id': r['record_id'], 'properties': diff,
                            '_who': '%s / %s' % (iv['发货编号'] or '—', iv['产品型号'])})
    for k, r in inv_exist.items():
        if k in seen or num(r.get('库存数量')) == 0:
            continue
        note = (s(r.get('备注')) + '；%s 快照中已消失，数量置 0（原 %s）'
                % (TODAY, r.get('库存数量'))).strip('；')
        inv_gone.append({'record_id': r['record_id'], 'properties': {
            '库存数量': {'number': 0}, '更新日期': {'date': TODAY},
            '最近更新时间': {'text': NOW}, '来源文件': {'text': SRC_NAME},
            '备注': {'text': note}},
            '_who': '%s / %s' % (k[0] or '—', k[1])})

    # ---- 报价
    prc_exist = {(s(r.get('产品型号')), s(r.get('客户'))): r for r in cur['prc']}
    prc_add, prc_upd = [], []
    for p in prices:
        k = (p['产品型号'], p['客户'])
        r = prc_exist.get(k)
        std = r.get('标准价') if r else None
        ratio = round(p['客户单价'] / std, 4) if std else None
        base_note = '历史成交 %d 次，区间 %s~%s' % (p['成交次数'], p['历史最低价'], p['历史最高价'])
        if p['_pack'] > 1:
            base_note += '；整包含 %d 件' % p['_pack']
        if not r:
            if not opt_ok('prc', '客户', p['客户']):
                continue
            prc_add.append({'产品型号': {'text': p['产品型号']}, '客户': {'select': p['客户']},
                            '客户单价': {'currency': p['客户单价']},
                            '最近成交日': {'date': p['最近成交日'] or None},
                            '生效日期': {'date': TODAY}, '备注': {'text': base_note},
                            **({'标准价': {'currency': std}, '折扣率': {'number': ratio}}
                               if std else {})})
            continue
        diff = {}
        if abs(num(r.get('客户单价')) - p['客户单价']) > 0.01:
            diff['客户单价'] = {'currency': p['客户单价']}
        if d10(r.get('最近成交日')) != p['最近成交日']:
            diff['最近成交日'] = {'date': p['最近成交日'] or None}
        # 备注不动：表里保留着「整包含 N 件」等人工折算痕迹，覆盖掉会造成信息丢失
        if diff and std:
            diff['折扣率'] = {'number': round(p['客户单价'] / std, 4)}
        if diff:
            prc_upd.append({'record_id': r['record_id'], 'properties': diff,
                            '_who': '%s / %s' % (p['产品型号'][:28], p['客户'])})

    # ---------------------------------------------------------------- 报告
    print('\n' + '-' * 72)
    print('差异摘要')
    print('-' * 72)
    inv_real = [u for u in inv_upd if set(u['properties']) - {'更新日期'}]
    inv_stamp = [u for u in inv_upd if set(u['properties']) == {'更新日期'}]
    print('订单  新增 %-3d  更新 %-3d  状态待人工 %-3d' % (len(ord_add), len(ord_upd), len(ord_state_only)))
    print('回款  新增 %-3d' % len(pay_add))
    print('库存  新增 %-3d  实质更新 %-3d  仅刷新时间戳 %-3d  快照中消失（置 0）%d'
          % (len(inv_add), len(inv_real), len(inv_stamp), len(inv_gone)))
    print('报价  新增 %-3d  更新 %-3d' % (len(prc_add), len(prc_upd)))

    for u in ord_upd[:8]:
        print('  订单更新 %-34s %s%s' % (u['_who'][:34], '/'.join(u['properties'].keys()),
                                        ('  [状态变化:' + '，'.join(u['_sel']) + ']' if u['_sel'] else '')))
    if len(ord_upd) > 8:
        print('  ... 另有 %d 条' % (len(ord_upd) - 8))
    if ord_state_only:
        print('\n  以下订单仅 select 状态字段有变化，脚本不自动改（改 select 会清空整列），请在网页上手动更新：')
        for u in ord_state_only[:10]:
            print('    需人工 %-32s %s' % (u['_who'][:32], '，'.join(u['_sel'])))
        if len(ord_state_only) > 10:
            print('    ... 另有 %d 条' % (len(ord_state_only) - 10))
    for u in inv_real[:8]:
        print('  库存变化 %-34s %s' % (u['_who'][:34], '/'.join(u['properties'].keys())))
    if len(inv_real) > 8:
        print('  ... 另有 %d 条' % (len(inv_real) - 8))
    if inv_stamp:
        print('  另有 %d 条库存仅在今日快照中出现（数量无变化），仅刷新更新日期' % len(inv_stamp))
    for u in inv_gone[:5]:
        print('  库存消失 %-34s → 数量置 0' % u['_who'][:34])
    for u in prc_upd[:5]:
        print('  报价更新 %-34s %s' % (u['_who'][:34], '/'.join(u['properties'].keys())))

    if cust_new:
        print('\n⚠️  报表里的新客户（CRM 客户表还没有）: %s' % '、'.join(cust_new))
    if missing_cust:
        extra_missing = [c for c in missing_cust if c not in cust_new]
        if extra_missing:
            print('⚠️  以下客户不在订单表 select 选项中，其订单会被跳过: %s' % '、'.join(extra_missing))
            print('    （扩充 select 选项会清空该列，需走「备份→加选项→还原」专用流程）')

    total = len(ord_add) + len(ord_upd) + len(pay_add) + len(inv_add) + len(inv_upd) + len(inv_gone) + len(prc_add) + len(prc_upd)
    if total == 0:
        print('\n✅  无差异：CRM 已是最新，本次无需写入。')

    # --dump：把差异明细（含 CRM 现值 vs 报表新值）落到 last_diff.json，供人工复核
    if '--dump' in sys.argv:
        dump = {'源文件': os.path.basename(src), '日期': TODAY,
                '订单新增': ord_add, '订单更新': ord_upd,
                '回款新增': pay_add, '库存新增': inv_add,
                '库存更新': inv_real, '库存置零': inv_gone,
                '报价新增': prc_add, '报价更新': prc_upd}
        with open(os.path.join(BASE, 'last_diff.json'), 'w', encoding='utf-8') as fh:
            json.dump(dump, fh, ensure_ascii=False, indent=1, default=str)
        print('\n差异明细已写入:', os.path.join(BASE, 'last_diff.json'))

    if not apply:
        print('\n这是 dry-run。确认无误后加 --apply 实际写入。')
        return

    if sys.stdin.isatty():
        ans = input('\n确认写入？(y/n) ')
        if ans.strip().lower() != 'y':
            print('已取消')
            return

    def write(dbid, rows, label):
        if not rows:
            return 0
        ok = 0
        for i in range(0, len(rows), 80):
            out = run(['database/batch_update_database_records.py' if rows[0].get('record_id')
                       else 'database/batch_add_database_records.py',
                       '--database-id', dbid, '--records',
                       json.dumps(rows[i:i + 80], ensure_ascii=False)]).stdout
            ok += out.count('"success": true')
        print('%s: %d' % (label, ok))
        return ok

    print('\n写入中...')
    write(IDS['ord'], ord_add, '订单新增')
    write(IDS['ord'], ord_upd, '订单更新')
    write(IDS['pay'], pay_add, '回款新增')
    write(IDS['inv'], inv_add, '库存新增')
    write(IDS['inv'], inv_upd, '库存更新')
    write(IDS['inv'], inv_gone, '库存置零')
    write(IDS['prc'], prc_add, '报价新增')
    write(IDS['prc'], prc_upd, '报价更新')

    summary = ('订单 +%d/±%d，回款 +%d，库存 +%d/±%d/归零%d，报价 +%d/±%d'
               % (len(ord_add), len(ord_upd), len(pay_add), len(inv_add), len(inv_upd),
                  len(inv_gone), len(prc_add), len(prc_upd)))
    log = [{'同步编号': {'text': 'SYNC-%s' % TODAY.replace('-', '')},
            '同步日期': {'date': TODAY}, '同步时间': {'text': NOW},
            '源文件': {'text': os.path.basename(src)},
            '订单新增': {'number': len(ord_add)}, '订单更新': {'number': len(ord_upd)},
            '回款新增': {'number': len(pay_add)}, '库存快照': {'number': len(invs)},
            '客户新增': {'number': len(cust_new)},
            '报价更新': {'number': len(prc_add) + len(prc_upd)},
            '执行方式': {'select': '手动上传'}, '差异摘要': {'text': summary},
            '备注': {'text': ('新客户: ' + '、'.join(cust_new)) if cust_new else ''}}]
    out = run(['database/batch_add_database_records.py', '--database-id', IDS['sync'],
               '--records', json.dumps(log, ensure_ascii=False)]).stdout
    print('同步日志:', out[:120])
    print('\n✅ 同步完成:', summary)


if __name__ == '__main__':
    main()
