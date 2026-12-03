# -*- coding: utf-8 -*-
"""DJI 库存报价图生成（按《DJI 库存报价图生成规则》v1.0，2026-10-30 定稿）

规则要点：
  1. 数据源 = 本次最新《客户订单情况》Excel 的「美仓订单外库存」Sheet
     （按 Sheet 名定位，找不到再回退倒数第二个）
  2. 数量 = 「数量合计」列（合并单元格首行值 = 该产品分组的箱数合计）。
     ⚠️ 型号含「*N」= 每箱 N 件，数量列是**箱数**，必须相乘得件数：
     件数 = 数量合计 × N（2026-11-04 Jerry 定，2026-12-02 复核确认恢复）。
     「数量合计」列公式只是 =SUM(库存数量列)，同单位求和、未做箱规折算，
     不是「已折算好的件数」。回退到「数量」列（分批次箱数）时同样逐行乘 N。
  3. 售价 = 腾讯文档《Drones报价表总表》D 列常规售价（实时读取，权威源）；
     https://docs.qq.com/sheet/<your-file-id> ；E 列最低售价不进图；F 列=箱规
  4. ETA：在美仓→On Hand；航班在途→8-12 Days；待确认航班→12-15 Days；清关中→3-5 Days
  5. 同产品不同 ETA 必须分行
  6. 排除：单独 Strap、零/负库存、本次剔除 TB100C
  7. 五列：Product | Available Qty | Unit Price (USD) | ETA | Units / Carton (MOQ)
  8. 异常一律在图外反馈，不混入客户图
"""
import csv, io, json, os, re, subprocess, sys, urllib.parse, urllib.request
from collections import OrderedDict
from datetime import datetime, timedelta, timezone

# 报价日期固定按北京时间取（Jerry 业务在国内；本机是 PST，直接 now() 会差一天，2026-11-02 修）
CST = timezone(timedelta(hours=8))


def now_cst():
    return datetime.now(CST)

import openpyxl
import config
import dbx

BASE = config.OUTPUT_DIR
OUT = os.path.join(config.OUTPUT_DIR, 'quote_png_v2')
os.makedirs(OUT, exist_ok=True)

# 权威售价源：腾讯文档《Drones报价表总表》
TDOC_URL = config.TDOC_URL
TDOC_FILE_ID = config.TDOC_FILE_ID
TDOC_SHEET_ID = config.TDOC_SHEET_ID      # 工作表1
TDOC_HEADER_ROW = config.TDOC_HEADER_ROW
QUOTE_CACHE = config.QUOTE_CSV

CHROME = config.CHROME

# 本次单次要求：剔除 TB100C（规则 §9，不是永久禁售）
EXCLUDE_THIS_TIME = ['TB100C']

# 含 Strap 字样但**不是**单独背带、必须保留的套装（规则 §4 固定套装 6400/Set）
# 背景：旧逻辑「型号含 strap 就排除」会误杀这个套装（Bug #6）
STRAP_KEEP = {'DJI Matrice 4TD with RC Plus 2 and Carrying Case Strap'}

# ---- 单一事实源：脚本算完写快照表；CRM 页面只读快照，不再自己算 ----
SNAPSHOT_DB = 'jIXlg2aJKBM5pYv1XOA6IB'      # 报价图快照
GENERAL_QUOTE_DB = 'sZIhhk2Ygvup8aizFSxqG6' # 通用报价表（页面分客户报价/兜底用）
INVENTORY_DB = 'MBjGrKW7bzSzgA8xtPrtN9'     # 库存表（--from-crm 数据源）


def _tdoc_cli():
    """本地版默认返回 CSV 兼容 CLI；开 CRM_TDOC_ONLINE 才定位在线插件。"""
    if config.TDOC_ONLINE and config.TDOC_FILE_ID:
        import glob
        pat = os.path.expanduser('~/.workbuddy/plugins/cache/workbuddy-builtin/'
                                 'tencent-docs-plugin/*/skills/tencent-docs/tencentdocs.py')
        c = sorted(glob.glob(pat))
        if not c:
            raise RuntimeError('未找到腾讯文档插件 CLI：%s' % pat)
        return c[-1]
    return os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       'tdoc_local.py')


def _parse_quote_csv(raw):
    rows = list(csv.reader(io.StringIO(raw)))
    out = []
    for r in rows[TDOC_HEADER_ROW + 1:]:
        if not r or not (r[0] or '').strip():
            continue
        def cl(v):
            return (v or '').strip().replace(',', '').replace('$', '').replace('USD', '').strip()
        out.append({'name': r[0].strip(),
                    'sku': (r[1] or '').strip() if len(r) > 1 else '',
                    'ean': (r[2] or '').strip() if len(r) > 2 else '',
                    'price': cl(r[3]) if len(r) > 3 else '',
                    'low': cl(r[4]) if len(r) > 4 else '',
                    'carton': (r[5] or '').strip() if len(r) > 5 else '',
                    'cat': (r[6] or '').strip() if len(r) > 6 else ''})
    return out


def fetch_price_sheet():
    """实时读取腾讯文档《Drones报价表总表》（权威源，2026-10-30 Jerry 指定）。
    列：A产品名 | B SKU | C EAN | D价格 | E最低售价 | F每箱数量 | G产品类别
    E 列最低售价是内部参考，绝不进客户图。"""
    cli = _tdoc_cli()
    args = json.dumps({'file_id': TDOC_FILE_ID, 'sheet_id': TDOC_SHEET_ID,
                       'start_row': 0, 'end_row': 299, 'start_col': 0,
                       'end_col': 6, 'return_csv': True})
    try:
        p = subprocess.run(['python3', cli, 'tdoc_call', 'sheet-mcp',
                            'get_cell_data', args],
                           capture_output=True, text=True, timeout=120)
        payload = json.loads(p.stdout)
        inner = json.loads(payload['result']['content'][0]['text'])
        raw = inner.get('csv_data') or ''
        if not raw.strip():
            raise RuntimeError('腾讯文档返回空内容')
        open(QUOTE_CACHE, 'w', encoding='utf-8').write(raw)
        out = _parse_quote_csv(raw)
        print('售价源: %s' % (('腾讯文档 ' + TDOC_URL) if config.TDOC_ONLINE
                     else ('本地报价 CSV ' + os.path.basename(config.QUOTE_CSV))))
        return out
    except Exception as e:
        if os.path.exists(QUOTE_CACHE):
            print('!! 腾讯文档读取失败（%s），改用上次缓存 %s' % (e, os.path.basename(QUOTE_CACHE)))
            return _parse_quote_csv(open(QUOTE_CACHE, encoding='utf-8').read())
        raise


ALIAS = {
    'DJI Matrice 4TD': 'DJI Matrice 4TD',
    'H30T': 'DJI Zenmuse H30T',
    'M4E': 'DJI Matrice 4E (M4E)',
    'M4T': 'DJI Matrice 4T (M4T)',
    'Matrice 4T': 'DJI Matrice 4T (M4T)',
    'Matrice 4D': 'DJI Matrice 4D',
    'Matrice 400': 'DJI Matrice 400 (M400)',
    'Zenmuse L3': 'DJI Zenmuse L3',
    'Zenmuse S1': 'Zenmuse S1',
    '禅思S1': 'Zenmuse S1',
    'Zenmuse V1': 'DJI Zenmuse V1 Speaker',
    '禅思P1': 'DJI Zenmuse P1',
    'M3M': 'DJI Mavic 3 Multispectral',
    'BS100电池箱': 'DJI BS100 Intelligent Battery Station',
    'D-RTK3中继站固定部署版': 'D-RTK 3 Relay Fixed Deployment Version',
    'D-RTK3多功能基站': 'DJI D-RTK 3 Multifunctional Station',
    'AS1': 'DJI AS1 Speaker',
    'AL1': 'DJI Zenmuse AL1',
    'WB37电池': 'DJI WB37 Intelligent Battery (4920mAh)',
    'M4D电池': 'DJI Matrice 4D Series Battery',
    'M4系列电池': 'DJI Matrice 4 Series Battery',
    # 2026-11-23 Jerry 确认：M4T电池 = DJI Matrice 4 Series Battery（DJI 官方确认
    # Matrice 4T 与 4E 共用同一款电池），库存表新写法，此前 312 个未匹配被丢在图外
    'M4T电池': 'DJI Matrice 4 Series Battery',
    'TB100电池': 'DJI TB100 Intelligent Battery',
    'DJI RC PLUS 2': 'DJI RC Plus 2 Controller',
    'DJI Matrice 4 行业系列螺旋桨': 'DJI Matrice 4 Series Propellers',
    'DJI 240W 桌面充电器': 'DJI 240W Power Adapter for Matrice 4/4D Series',
    'DJI Matrice 4D 系列 240W 充电管家': 'DJI 240W Charging Hub for Matrice 4D Series',
    # 2026-10-30 按腾讯文档《Drones报价表总表》补全（原 Google Sheet 缺价/缺名）
    'DJI Matrice 4 行业系列桨叶保护罩(PJ01)': 'DJI Matrice 4 Series Propeller Guard',
    'DJI Matrice 4D 系列静音抗结冰桨叶': 'DJI Matrice 4D Series Low-Noise Anti-Ice Propellers',
    'DJI Matrice 400 2510F 螺旋桨': 'DJI Matrice 400 2510F Propeller',
    'DJI Matrice 4 行业系列充电管家(200W)': 'DJI Matrice 4 Series Charging Hub (200W)',
    '妙算 3 配件包（Matrice 4 系列)': 'DJI Manifold 3 Accessory Kit (Matrice 4 Series)',
    # 2026-11-06 补全：库存表写中文名、报价总表写英文名，之前这 4 个 SKU 全部
    # 「未匹配到报价总表产品」被丢在图外（客户看到的库存图缺云台组件/妙算3配件包）
    'DJI Matrice 400 双云台组件': 'DJI Matrice 400 Dual Gimbal Connector',
    'DJI Matrice 400 第三云台组件': 'DJI Matrice 400 Third Gimbal Connector',
    '妙算 3 配件包（Matrice 400 系列)': 'DJI Manifold 3 Accessory Kit (Matrice 400)',
    '妙算 3 配件包（Matrice 4D 系列)': 'DJI Manifold 3 Accessory Kit (Matrice 4D Series)',
    # 2026-11-16 Jerry 确认：库存表「M4TD RC PLUS 2」= 4TD 含遥控器与背带的固定套装
    # （不是单独背带，STRAP_KEEP 里已放行）；此前未匹配 → 30 台被丢在图外
    'M4TD RC PLUS 2': 'DJI Matrice 4TD with RC Plus 2 and Carrying Case Strap',
    # 2026-11-18 Jerry 确认：库存表「DOCK 3」= 报价总表「DJI Dock 3」($8,100 / 每箱 1)
    'DOCK 3': 'DJI Dock 3',
    # 2026-11-18 Jerry 确认：TB65 智能飞行电池，$600 / 每箱 8（已补进报价总表）
    # 2026-12-01 Jerry 定：腾讯文档报价总表正式产品名改为「DJI TB65 Intelligent Flight Battery」
    'TB65智能飞行电池': 'DJI TB65 Intelligent Flight Battery',
}


def strip_star(m):
    return re.sub(r'\*\s*\d+\s*(pcs)?', '', m, flags=re.I).strip()


STAR_RE = re.compile(r'\*\s*(\d+)\s*(pcs)?', re.I)


def box_units(model):
    """型号含 *N → 每箱 N 个（库存数量列 = 箱数，须乘）。返回 N 或 None。"""
    m = STAR_RE.search(model)
    return int(m.group(1)) if m else None


def match_product(model, pricelist):
    base = strip_star(model)
    # 1. 别名精确命中
    if base in ALIAS:
        return ALIAS[base]
    # 2. 别名前缀命中：按 key 长度从长到短，避免短 key 抢走长 key
    #    （如「妙算 3 配件包（Matrice 4 系列)」不应抢走「（Matrice 400 系列)」）
    for k in sorted(ALIAS, key=len, reverse=True):
        if base.startswith(k):
            return ALIAS[k]
    # 3. 报价表原名精确命中
    b = base.lower()
    for p in pricelist:
        if p['name'].lower() == b:
            return p['name']
    return None


def check_alias_targets(pricelist):
    """启动自检：别名指向的报价总表产品名必须真实存在，防止改名后静默丢行。"""
    names = {p['name'] for p in pricelist}
    bad = sorted({v for v in ALIAS.values() if v and v not in names})
    if bad:
        print('!! 别名指向的报价总表产品名不存在（这些 SKU 会进异常反馈）：')
        for b in bad:
            print('   - %s' % b)
    return bad


def eta_of(status):
    s = (status or '').strip()
    if '清关' in s:
        return '3-5 Days'
    if '待' in s or '等待' in s:
        return '12-15 Days'          # 待确认航班 / 等待安排航班
    if '航班' in s or '在途' in s:
        return '8-12 Days'           # 航班在途，未注明等待航班
    if '在美仓' in s:
        return 'On Hand'
    return None                      # 无法判断 → 不进图，反馈


def money(v):
    return '${:,.2f}'.format(float(v))


def _db_call(name, payload):
    """本地版：统一走 dbx 适配层（SQLite 或可选 WorkBuddy 后端）。"""
    return dbx.call(name, payload)


def push_snapshot(rows, src, quote_date):
    """把本次算好的报价行写入「报价图快照」表（先清空旧批次，再写入新批次）。

    CRM 页面「生成报价图」从这里读，保证页面与 PNG 完全一致（消除双实现不同源）。"""
    batch = now_cst().strftime('%Y-%m-%d %H:%M')
    # 1. 清空旧快照
    try:
        old = _db_call('query_database_record',
                       {'database_id': SNAPSHOT_DB, 'page_size': 500})
        ids = [r.get('record_id') for r in old.get('results', []) if r.get('record_id')]
        if ids:
            _db_call('batch_delete_database_records',
                     {'database_id': SNAPSHOT_DB, 'record_ids': ids})
    except Exception as e:
        print('!! 清空旧快照失败（继续写入）：%s' % e)
    # 2. 写入新快照
    recs = []
    for i, r in enumerate(rows):
        recs.append({
            '批次': {'text': batch},
            '产品名': {'text': r['product']},
            '数量': {'number': int(r['qty'])},
            '单价': {'currency': float(r['price'])},
            'ETA': {'text': r['eta']},
            'MOQ': {'number': int(float(r['carton'] or 1))},
            '排序': {'number': i},
            '源Excel': {'text': os.path.basename(src)},
        })
    if not recs:
        print('快照：无行可写')
        return None
    # 分批写，单批 20 条，避免整批失败
    ok = 0
    for i in range(0, len(recs), 20):
        res = _db_call('batch_add_database_records',
                       {'database_id': SNAPSHOT_DB, 'records': recs[i:i + 20]})
        ok += sum(1 for x in res.get('results', []) if x.get('success'))
    print('快照：写入 %d/%d 行（批次 %s）' % (ok, len(recs), batch))
    return batch


def sync_general_quote(pricelist):
    """把腾讯文档权威价（D列价格 / F列每箱数量）回写「通用报价表」。

    目的：页面「分客户报价查询」与兜底逻辑读同一份数据，避免与 PNG 口径漂移（Bug #2/#3）。
    E 列最低售价是内部参考，绝不写入。"""
    try:
        cur = _db_call('query_database_record',
                       {'database_id': GENERAL_QUOTE_DB, 'page_size': 500})
        rows = cur.get('results', [])
    except Exception as e:
        print('!! 读取通用报价表失败，跳过回写：%s' % e)
        return
    import re as _re
    def nk(s):
        return _re.sub(r'\s+', ' ', (s or '').strip().lower())
    tmap = {nk(p['name']): p for p in pricelist}
    today = now_cst().strftime('%Y-%m-%d')
    patch = []
    for r in rows:
        t = tmap.get(nk(r.get('产品名')))
        if not t:
            continue
        props = {}
        try:
            tp = float(t['price']) if t['price'] else None
        except Exception:
            tp = None
        if tp is not None and (r.get('常规售价') is None or abs(float(r.get('常规售价')) - tp) > 0.005):
            props['常规售价'] = {'currency': tp}
        try:
            tm = int(float(t['carton'])) if t['carton'] else None
        except Exception:
            tm = None
        if tm is not None and (r.get('MOQ') is None or int(r.get('MOQ')) != tm):
            props['MOQ'] = {'number': tm}
        if props:
            props['更新日期'] = {'date': today}
            patch.append({'record_id': r['record_id'], 'properties': props})
    if not patch:
        print('通用报价表：已是最新，无需回写')
        return
    res = _db_call('batch_update_database_records',
                   {'database_id': GENERAL_QUOTE_DB, 'records': patch})
    ok = sum(1 for x in res.get('results', []) if x.get('success'))
    print('通用报价表：回写 %d/%d 条（价格/箱规）' % (ok, len(patch)))


def build_html(rows, quote_date):
    body = []
    for r in rows:
        body.append('<tr><td class="prod">%s</td><td class="num">%s</td><td class="num">%s</td>'
                    '<td class="mid">%s</td><td class="num">%s</td></tr>'
                    % (r['product'], r['qty'], money(r['price']), r['eta'], r['carton']))
    return """<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><style>
  *{box-sizing:border-box}
  body{margin:0;padding:24px;background:#fff;font-family:-apple-system,"Helvetica Neue",Arial,sans-serif}
  h1{font-size:19px;font-weight:700;color:#111;margin:0 0 4px;letter-spacing:.3px}
  .sub{font-size:12px;color:#5A6B7C;margin:0 0 14px}
  table{border-collapse:collapse;width:100%%;table-layout:fixed}
  th{background:#DCE6F1;color:#1F2937;font-size:12px;font-weight:700;padding:9px 10px;
     border:1px solid #6B7A8F;text-align:center}
  th.prod{text-align:left}
  td{border:1px solid #6B7A8F;font-size:12.5px;padding:8px 10px;color:#111;background:#fff}
  tr:nth-child(even) td{background:#F4F7FB}
  td.prod{text-align:left}
  td.num{text-align:right;font-variant-numeric:tabular-nums}
  td.mid{text-align:center}
  .foot{font-size:11px;color:#5A6B7C;margin-top:10px}
</style></head><body>
<h1>DJI AVAILABLE INVENTORY &amp; QUOTATION</h1>
<div class="sub">Quote Date: %s</div>
<table>
  <colgroup><col><col style="width:96px"><col style="width:130px"><col style="width:96px"><col style="width:120px"></colgroup>
  <thead><tr><th class="prod">Product</th><th>Available Qty</th><th>Unit Price (USD)</th>
  <th>ETA</th><th>Units / Carton (MOQ)</th></tr></thead>
  <tbody>%s</tbody>
</table>
<div class="foot">ETA is estimated warehouse availability; customer delivery time is additional.<br>Ordered quantity must be multiple of cartons.</div>
</body></html>""" % (quote_date, '\n'.join(body))


def _crm_sync_date():
    """从库存表取最近一次同步日期（用于快照溯源标注）"""
    try:
        cur = _db_call('query_database_record', {'database_id': INVENTORY_DB, 'page_size': 500})
        ds = [str(r.get('最近更新时间') or r.get('更新日期') or '')[:10]
              for r in cur.get('results', [])]
        ds = [d for d in ds if d and d != 'None']
        return max(ds) if ds else '未知'
    except Exception:
        return '未知'


def load_rows_from_crm(pricelist, pmap):
    """兜底数据源：从 CRM 库存表重建报价行。

    用途：源 Excel（微信临时文件）没留存时，库存表是最新一次同步的快照，
    与 Excel 倒数第二个 sheet 同源。Excel 在时不要用这个（Excel 才是权威源）。"""
    import re as _re
    cur = _db_call('query_database_record', {'database_id': INVENTORY_DB, 'page_size': 500})
    recs = cur.get('results', [])
    print('CRM库存表读取: %d 行' % len(recs))
    items, anomaly, star_items = [], [], []
    for r in recs:
        model = (r.get('产品型号') or '').strip()
        qty = r.get('库存数量') or 0
        try:
            qty = float(qty)
        except Exception:
            qty = 0
        status = (r.get('库存状态') or '').strip()
        if not model or qty <= 0:
            continue
        n = box_units(model)
        if n:
            qty = qty * n
        if any(x.lower() in model.lower() for x in EXCLUDE_THIS_TIME):
            anomaly.append({'model': model, 'qty': qty, 'reason': '本次要求剔除 TB100C'})
            continue
        eta = eta_of(status)
        if eta is None:
            anomaly.append({'model': model, 'qty': qty, 'reason': 'ETA 状态无法判断(%s)' % status})
            continue
        prod = match_product(model, pricelist)
        if ('背带' in model or 'strap' in model.lower()) and prod not in STRAP_KEEP:
            anomaly.append({'model': model, 'qty': qty, 'reason': '单独 Strap，规则排除'})
            continue
        if prod is None:
            anomaly.append({'model': model, 'qty': qty, 'reason': '未匹配到报价总表产品'})
            continue
        p = pmap.get(prod)
        if not p or not p['price']:
            anomaly.append({'model': model, 'qty': qty, 'reason': '报价总表缺常规售价(%s)' % prod})
            continue
        if _re.search(r'\*\s*\d+', model):
            star_items.append({'model': model, 'qty': qty, 'as': prod})
        carton = p['carton'] or '1'
        items.append({'product': prod, 'qty': int(qty), 'price': float(p['price']),
                      'eta': eta, 'carton': carton, 'cat': p['cat']})
    agg = OrderedDict()
    for it in items:
        k = (it['product'], it['eta'])
        if k not in agg:
            agg[k] = dict(it)
        else:
            agg[k]['qty'] += it['qty']
    rows = sorted(agg.values(), key=lambda x: (
        {'On Hand': 0, '3-5 Days': 1, '8-12 Days': 2, '12-15 Days': 3}.get(x['eta'], 9),
        -x['qty']))
    return rows, anomaly, star_items


def main():
    args = [a for a in sys.argv[1:]]
    from_crm = '--from-crm' in args
    no_push = '--no-push' in args      # 只出 PNG，不写快照表（如：扣减已接单后的模拟库存图）
    args = [a for a in args if a not in ('--from-crm', '--no-push')]
    src = args[0] if args else os.path.join(BASE, '客户订单情况（更新10-30）.xlsx')

    pricelist = fetch_price_sheet()
    pmap = {p['name']: p for p in pricelist}
    print('报价总表读取: %d 条' % len(pricelist))
    check_alias_targets(pricelist)

    if from_crm:
        # 兜底：源 Excel 不在手边，用 CRM 库存表（最近一次同步的快照）重建
        rows, anomaly, star_items = load_rows_from_crm(pricelist, pmap)
        src_label = 'CRM库存表（%s 同步）' % _crm_sync_date()
    else:
        src_label = None
        wb = openpyxl.load_workbook(src, data_only=True)
        # 按名称定位库存 Sheet（「美仓订单外库存」），找不到再回退倒数第二个
        if '美仓订单外库存' in wb.sheetnames:
            sheet = '美仓订单外库存'
        else:
            sheet = wb.sheetnames[-2]
        ws = wb[sheet]
        print('源文件: %s' % os.path.basename(src))
        print('库存Sheet: %s' % sheet)

        hdr = [str(c.value).strip() if c.value else '' for c in ws[2]]
        def ci(kw):
            for i, h in enumerate(hdr):
                if kw in h:
                    return i
            return None
        # 优先「数量合计」列（合并单元格首行值 = 该产品分组的箱数合计）
        # 注意：该列公式是 =SUM(库存数量列)，只是同单位求和，没有按箱规折算，
        # 所以带 *N 的型号仍须乘 N 才是件数。
        iModel, iStatus = ci('产品型号'), ci('状态')
        iQty = ci('数量合计')
        iQtyUsed = '数量合计'
        if iQty is None:
            iQty = ci('数量')
            iQtyUsed = '数量'

        items, anomaly, star_items = [], [], []
        for r in ws.iter_rows(min_row=3, values_only=True):
            model = r[iModel] if iModel is not None and iModel < len(r) else None
            if not model:
                continue
            model = str(model).strip()
            status = str(r[iStatus]).strip() if iStatus is not None and iStatus < len(r) and r[iStatus] else ''
            qty = r[iQty] if iQty is not None and iQty < len(r) else 0
            try:
                qty = float(qty)
            except Exception:
                qty = 0
            if qty <= 0:
                continue
            # 数量列单位为「箱数」：型号含 *N（每箱 N 件）时相乘得到件数。
            # 「数量合计」列只是 SUM(库存数量)，未做折算，同样要乘（2026-11-04 口径恢复）。
            n = box_units(model)
            if n:
                qty = qty * n
            if any(x.lower() in model.lower() for x in EXCLUDE_THIS_TIME):
                anomaly.append({'model': model, 'qty': qty, 'reason': '本次要求剔除 TB100C'})
                continue
            eta = eta_of(status)
            if eta is None:
                anomaly.append({'model': model, 'qty': qty, 'reason': 'ETA 状态无法判断(%s)' % status})
                continue
            prod = match_product(model, pricelist)
            # 单独背带不报价；但含 Strap 字样的**固定套装**要保留（Bug #6）
            if ('背带' in model or 'strap' in model.lower()) and prod not in STRAP_KEEP:
                anomaly.append({'model': model, 'qty': qty, 'reason': '单独 Strap，规则排除'})
                continue
            if prod is None:
                anomaly.append({'model': model, 'qty': qty, 'reason': '未匹配到报价总表产品'})
                continue
            p = pmap.get(prod)
            if not p or not p['price']:
                anomaly.append({'model': model, 'qty': qty, 'reason': '报价总表缺常规售价(%s)' % prod})
                continue
            if re.search(r'\*\s*\d+', model):
                star_items.append({'model': model, 'qty': qty, 'as': prod})
            carton = p['carton'] or '1'
            items.append({'product': prod, 'qty': int(qty), 'price': float(p['price']),
                          'eta': eta, 'carton': carton, 'cat': p['cat']})

        # 同产品同 ETA 合并；不同 ETA 分行
        agg = OrderedDict()
        for it in items:
            k = (it['product'], it['eta'])
            if k not in agg:
                agg[k] = dict(it)
            else:
                agg[k]['qty'] += it['qty']
        rows = sorted(agg.values(), key=lambda x: (
            {'On Hand': 0, '3-5 Days': 1, '8-12 Days': 2, '12-15 Days': 3}.get(x['eta'], 9),
            -x['qty']))

    print('\n可出图 %d 行，异常 %d 项' % (len(rows), len(anomaly)))
    for r in rows:
        print('  %-52s %5d  %10s  %-10s %s' % (r['product'][:52], r['qty'], money(r['price']), r['eta'], r['carton']))
    if anomaly:
        print('\n--- 异常（图外反馈）---')
        for a in anomaly:
            print('  %-34s qty=%-6s %s' % (a['model'][:34], a['qty'], a['reason']))
    if star_items:
        print('\n--- 型号含 *N（已按 箱数 × 每箱N 折算件数）---')
        for s in star_items:
            print('  %-30s qty=%-6s → %s' % (s['model'][:30], s['qty'], s['as']))

    quote_date = now_cst().strftime('%Y-%m-%d')
    # 单一事实源：写快照表（供 CRM 页面读）+ 回写通用报价表（价格/箱规）
    # --no-push 时跳过（用于模拟/扣减场景，不污染正式快照）
    if no_push:
        print('\n(--no-push：不写快照表，仅出 PNG)')
    else:
        try:
            push_snapshot(rows, src_label or src, quote_date)
            sync_general_quote(pricelist)
        except Exception as e:
            print('!! 写库失败（不影响出 PNG）：%s' % e)

    html = build_html(rows, quote_date)
    hp = os.path.join(OUT, 'quote.html')
    open(hp, 'w', encoding='utf-8').write(html)
    h = 90 + 40 + len(rows) * 32 + 70
    png = os.path.join(OUT, 'DJI_Available_Inventory_%s.png' % quote_date.replace('-', ''))
    subprocess.run([CHROME, '--headless=new', '--no-sandbox', '--disable-gpu',
                    '--disable-software-rasterizer', '--disable-dev-shm-usage', '--hide-scrollbars',
                    '--screenshot=%s' % png, '--window-size=1160,%d' % h,
                    '--default-background-color=FFFFFFFF', 'file://%s' % hp],
                   capture_output=True)
    # 裁白边
    try:
        from PIL import Image, ImageChops
        im = Image.open(png).convert('RGB')
        diff = ImageChops.difference(im, Image.new(im.mode, im.size, (255, 255, 255)))
        bb = diff.getbbox()
        if bb:
            w, h2 = im.size
            pad = 16
            im.crop((max(0, bb[0]-pad), max(0, bb[1]-pad), min(w, bb[2]+pad), min(h2, bb[3]+pad))).save(png)
    except Exception:
        pass
    print('\nPNG: %s' % png)


if __name__ == '__main__':
    main()
