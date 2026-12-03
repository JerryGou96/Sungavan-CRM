#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按《客户回款图生成规则》v1.0，从 CRM「待回款明细」表读数据生成 Outstanding Balance 图。

替代 gen_osd_v2.py（那份数据硬编码在 DATA 字典里，换客户就得改代码）。

规则要点：
  - 六列：PO | PI | Product | Qty | Unit Price (USD) | Outstanding Balance (USD)
  - Qty = 待回款数量（表里的「数量」），Unit Price = 该笔成交单价
  - 4.2 明细小计 ≠ PI 总额（说明扣过款，只剩整单余额）→ 右侧纵���合并，只显示一次
  - 4.3 明细小计 = PI 总额 → 逐行显示各自金额
  - 金额 2 位小数 + 千分位；PO 缺失显示 —；不含小计行，末尾只有 Total

用法：
  python3 osd_image.py              # 全部客户
  python3 osd_image.py UAS          # 指定客户（大小写/空格模糊匹配）
  python3 osd_image.py UAS "示例客户D"   # 多个客户，各出一张
  python3 osd_image.py --list       # 只看有哪些客户
"""
import os
import subprocess
import sys

from PIL import Image

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
import dbx
import config

OSD_TABLE = '9JEOGEMv35eJZNyGI0mHTv'
HTMLDIR = os.path.join(BASE, 'outstanding_html')
PNGDIR = os.path.join(BASE, 'outstanding_png')
os.makedirs(HTMLDIR, exist_ok=True)
os.makedirs(PNGDIR, exist_ok=True)

CHROME = config.CHROME
# 金额判定容差：绝对 0.5 美元 或 相对 0.5%，取大者（覆盖 425.18 这类非整数单价）
ABS_TOL = 0.5
REL_TOL = 0.005


def load_rows():
    rows = dbx.query(OSD_TABLE, page_size=500).get('results') or []
    out = []
    for r in rows:
        try:
            out.append({
                'cust': (r.get('客户') or '').strip(),
                'pi': (r.get('PI编号') or '').strip(),
                'po': (r.get('PO') or '').strip(),
                'prod': (r.get('产品名称') or '').strip(),
                'qty': float(r.get('数量') or 0),
                'price': float(r.get('单价') or 0),
                'amt': float(r.get('待回款金额') or 0),
            })
        except (TypeError, ValueError):
            continue
    return out


def build_blocks(rows):
    """客户 → PI 分组，产出与 gen_osd_v2 同结构的 blocks。

    block = (po, pi, mode, merged_amt, [(prod, qty, price, row_amt), ...])
    """
    by_cust = {}
    for r in rows:
        by_cust.setdefault(r['cust'], []).append(r)

    result = {}
    for cust, rs in by_cust.items():
        order, groups = [], {}
        for r in rs:                       # 保持表内原始顺序
            key = r['pi'] or '(无PI)'
            if key not in groups:
                groups[key] = []
                order.append(key)
            groups[key].append(r)

        blocks = []
        for key in order:
            items = groups[key]
            # 2026-11-23 Jerry 定：同一 PI 多行金额要【求和】。
            # 旧逻辑取 max()，会把同 PI 第二行起的金额（如 示例客户B 102003
            # 的 504 个电池 $84,168）整笔漏掉；若金额只记在首行、其余行为 0，
            # 求和结果与 max 一致，不影响老数据。
            pi_total = sum([float(i['amt'] or 0) for i in items])   # PI 金额 = 各行求和
            detail = sum(i['qty'] * i['price'] for i in items)
            tol = max(ABS_TOL, pi_total * REL_TOL)
            if abs(detail - pi_total) <= tol:
                mode, merged_amt = 'perrow', None              # 4.3 逐行
            else:
                mode, merged_amt = 'merged', pi_total          # 4.2 整单合并
            its = []
            for i in items:
                qty = int(i['qty']) if float(i['qty']).is_integer() else i['qty']
                its.append((i['prod'], qty, i['price'], i['qty'] * i['price']))
            blocks.append((items[0]['po'], key, mode, merged_amt, its))
        result[cust] = blocks
    return result


def match_customer(blocks, query):
    """大小写/空格无关的模糊匹配，找不到时给出候选。"""
    q = query.strip().lower().replace(' ', '')
    if q in {c.lower().replace(' ', '') for c in blocks}:
        for c in blocks:
            if c.lower().replace(' ', '') == q:
                return c
    hits = [c for c in blocks if q in c.lower().replace(' ', '')]
    if len(hits) == 1:
        return hits[0]
    if len(hits) > 1:
        raise SystemExit('匹配到多个客户：%s' % '、'.join(hits))
    raise SystemExit('没有客户叫「%s」。现有：%s'
                     % (query, '、'.join(sorted(blocks))))


def money(v):
    return '${:,.2f}'.format(float(v))


def build_html(cust, blocks):
    total = 0.0
    for po, pi, mode, amt, items in blocks:
        total += amt if mode == 'merged' else sum(i[3] for i in items)

    rows_html = []
    for po, pi, mode, amt, items in blocks:
        n = len(items)
        po_txt = po if po else '—'
        for idx, (prod, qty, price, amt_row) in enumerate(items):
            cells = []
            if idx == 0:
                cells.append(f'<td class="mid" rowspan="{n}">{po_txt}</td>')
                cells.append(f'<td class="mid" rowspan="{n}">{pi}</td>')
            cells.append(f'<td class="prod">{prod}</td>')
            cells.append(f'<td class="num">{qty}</td>')
            cells.append(f'<td class="num">{money(price)}</td>')
            if mode == 'merged':
                if idx == 0:
                    cells.append(f'<td class="num amt" rowspan="{n}">{money(amt)}</td>')
            else:
                cells.append(f'<td class="num amt">{money(amt_row)}</td>')
            rows_html.append('<tr>' + ''.join(cells) + '</tr>')

    n_rows = sum(len(b[4]) for b in blocks)
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><style>
  * {{ box-sizing: border-box; }}
  body {{ margin:0; padding:26px 26px 22px; background:#fff;
         font-family:-apple-system,"Helvetica Neue",Arial,sans-serif; }}
  h1 {{ font-size:19px; font-weight:700; color:#111; margin:0 0 14px; }}
  table {{ border-collapse:collapse; width:100%; table-layout:fixed; }}
  thead th {{ background:#DFE7F0; color:#1F2937; font-size:12.5px; font-weight:700;
              padding:10px 10px; text-align:center; border:1px solid #6B7A8F; }}
  thead th.prod {{ text-align:left; }}
  tbody td {{ border:1px solid #6B7A8F; font-size:12.5px; padding:8px 10px;
              color:#111; background:#fff; vertical-align:middle; }}
  td.prod {{ text-align:left; word-break:break-word; }}
  td.num {{ text-align:right; font-variant-numeric:tabular-nums; }}
  td.mid {{ text-align:center; font-weight:600; }}
  td.amt {{ font-weight:700; }}
  tfoot td {{ border:1px solid #6B7A8F; background:#DFE7F0; font-weight:700;
              font-size:13px; padding:10px; }}
  tfoot td.lbl {{ text-align:left; }}
  tfoot td.num {{ text-align:right; font-variant-numeric:tabular-nums; font-size:13.5px; }}
</style></head><body>
<h1>Outstanding Balance &mdash; {cust}</h1>
<table>
  <colgroup>
    <col style="width:100px"><col style="width:172px"><col>
    <col style="width:68px"><col style="width:116px"><col style="width:150px">
  </colgroup>
  <thead><tr>
    <th>PO</th><th>PI</th><th class="prod">Product</th>
    <th>Qty</th><th>Unit Price (USD)</th><th>Outstanding Balance (USD)</th>
  </tr></thead>
  <tbody>
    {chr(10).join(rows_html)}
  </tbody>
  <tfoot><tr>
    <td class="lbl" colspan="5">Total</td>
    <td class="num">{money(total)}</td>
  </tr></tfoot>
</table>
</body></html>""", n_rows, total


def trim_white(path):
    """裁掉四周纯白留白，让画布紧凑铺满。"""
    from PIL import ImageChops
    im = Image.open(path).convert('RGB')
    bg = Image.new(im.mode, im.size, (255, 255, 255))
    diff = ImageChops.difference(im, bg)
    bbox = diff.getbbox()
    if bbox:
        pad, (w, h) = 18, im.size
        box = (max(0, bbox[0] - pad), max(0, bbox[1] - pad),
               min(w, bbox[2] + pad), min(h, bbox[3] + pad))
        im = im.crop(box)
        im.save(path)
    return im.size


def render(cust, blocks):
    html, n_rows, total = build_html(cust, blocks)
    safe = cust.replace(' ', '_').replace('/', '_')
    hp = os.path.join(HTMLDIR, 'osd_%s.html' % safe)
    with open(hp, 'w', encoding='utf-8') as fh:
        fh.write(html)
    height = 70 + 40 + n_rows * 34 + 46 + 80
    png = os.path.join(PNGDIR, 'osd_%s.png' % safe)
    proc = subprocess.run(
        [CHROME, '--headless=new', '--no-sandbox', '--disable-gpu',
         '--disable-software-rasterizer', '--disable-dev-shm-usage',
         '--hide-scrollbars', f'--screenshot={png}',
         f'--window-size=1240,{height}',
         '--default-background-color=FFFFFFFF', f'file://{hp}'],
        capture_output=True)
    if proc.returncode != 0 or not os.path.exists(png):
        raise RuntimeError('截图失败：%s' % (proc.stderr or b'').decode('utf-8', 'ignore')[:300])
    size = trim_white(png)
    return png, size, n_rows, total


def main():
    args = [a for a in sys.argv[1:]]
    blocks_all = build_blocks(load_rows())
    if not blocks_all:
        raise SystemExit('待回款明细表里没有数据')

    if args and args[0] == '--list':
        for c in sorted(blocks_all):
            print(c)
        return

    names = [a for a in args if not a.startswith('-')]
    targets = ([match_customer(blocks_all, n) for n in names]
               if names else sorted(blocks_all))
    print('%-16s %5s %6s  %14s  %s' % ('客户', '行数', 'PI数', 'Total', 'PNG'))
    for cust in targets:
        png, size, n_rows, total = render(cust, blocks_all[cust])
        n_pi = len(blocks_all[cust])
        print('%-16s %5d %6d  %14s  %s (%dx%d)'
              % (cust, n_rows, n_pi, money(total), png, size[0], size[1]))


if __name__ == '__main__':
    main()
