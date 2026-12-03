#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""回款图（外部表格截图）→ OCR → 结构化 → 校验 → 写「待回款明细」表。

原理（不依赖中文表头 —— Vision 对中文表头识别不可靠）：
  1. macOS Vision OCR → 文本块（带归一化坐标）
  2. 按 y 聚类成行、按 x 聚类成列，构建网格
  3. 列语义按数据特征判定：
     · 单价列 u / 金额列 a：qty × u == a 全行命中
     · 待回款金额列：最右侧「稀疏」数字列（整单合并格，垂直居中）
     · 待回款数量列：单价列左侧紧邻的「密集」数字列
  4. 合并还原（规则 §2/§4.2 的逆运算）：
     · 客户/PO/PI：块内向下填充
     · 待回款金额：只写 PI 首行，其余留空 = 「整单合并」标记
  5. 校验（规则 §5）：行级 qty×price==amount；客户级 Σ==图上合计
     校验不过 → 拒绝写库，把异常列出来

用法：
  python3 osd_ocr.py <图片>              # 解析+校验，打印预览（不写库）
  python3 osd_ocr.py <图片> --json       # 输出 JSON（给小勾转发用）
  python3 osd_ocr.py <图片> --apply      # 写库（按客户全量替换，写前备份）
"""
import argparse
import json
import os
import re
import sys
from datetime import datetime
import config

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)

OSD_DB = '9JEOGEMv35eJZNyGI0mHTv'
CUST_DB = 'mAieGRu9CJg5tFtnDDZpxF'


def norm_name(s):
    return re.sub(r'[^a-z0-9\u4e00-\u9fff]', '', str(s).lower())


def known_customers():
    """CRM 客户表 → {归一名: 官方名}。"""
    import dbx
    rows = dbx.query(CUST_DB, page_size=200).get('results') or []
    out = {}
    for r in rows:
        nm = str(r.get('客户名称') or '').strip()
        if nm:
            out[norm_name(nm)] = nm
    return out
BACKUP_DIR = config.OUTPUT_DIR
Y_TOL = 0.035      # 行聚类阈值（行高约 0.05）
X_TOL = 0.028      # 列聚类阈值
CONF_FLOOR = 0.45  # 低于此置信度的非数字块丢弃（中文表头乱码在这里被滤掉）


# ---------------------------------------------------------------- OCR

def ocr(path):
    import Vision
    from Foundation import NSURL
    handler = Vision.VNImageRequestHandler.alloc().initWithURL_options_(
        NSURL.fileURLWithPath_(path), None)

    def run(level):
        out = []

        def cb(request, error):
            for o in (request.results() or []):
                c = o.topCandidates_(1)[0]
                b = o.boundingBox()
                out.append({'text': str(c.string()).strip(),
                            'x': float(b.origin.x) + float(b.size.width) / 2,
                            'y': float(b.origin.y) + float(b.size.height) / 2,
                            'x0': float(b.origin.x),
                            'x1': float(b.origin.x) + float(b.size.width),
                            'conf': float(c.confidence())})

        req = Vision.VNRecognizeTextRequest.alloc().initWithCompletionHandler_(cb)
        req.setRecognitionLevel_(level)
        req.setRecognitionLanguages_(['en-US', 'zh-Hans'])
        req.setUsesLanguageCorrection_(False)
        handler.performRequests_error_([req], None)
        return out

    # 混合模式（2026-11-01）：fast 文字干净但低清截图会漏整列数字，
    # accurate 数字全但文字烂。以 fast 为主体，acc 只补 fast 没覆盖的块。
    fast = run(0)
    acc = run(1)
    merged = list(fast)
    for a in acc:
        if not any(abs(f['x'] - a['x']) < 0.012 and abs(f['y'] - a['y']) < 0.008
                   for f in fast):
            merged.append(a)
    return merged


# ---------------------------------------------------------------- 聚类

def cluster1d(values, tol):
    """一维聚类，返回 [(中心, [元素...])]，按值排序。"""
    groups = []
    for v in sorted(values, key=lambda b: b['_k']):
        if groups and abs(v['_k'] - groups[-1][0]) <= tol:
            groups[-1][1].append(v)
            g = groups[-1][1]
            groups[-1][0] = sum(x['_k'] for x in g) / len(g)
        else:
            groups.append([v['_k'], [v]])
    return groups


def is_num(s):
    try:
        float(s.replace(',', ''))
        return True
    except (ValueError, AttributeError):
        return False


def num(s):
    return float(str(s).replace(',', ''))


# ---------------------------------------------------------------- 解析

# ---------------------------------------------------------------- 表格线

def vlines(path, x0n, x1n, dark=210):
    """检测 x∈[x0n,x1n] 竖条内的水平线段。返回 OCR 坐标（y 大在上，降序）。

    合并格内部没有横线穿过 —— 用「某竖条缺哪些线」即可精确测出合并格覆盖范围。
    """
    from PIL import Image
    im = Image.open(path).convert('L')
    w, h = im.size
    px = im.load()
    x0, x1 = max(0, int(x0n * w)), min(w, int(x1n * w))
    if x1 - x0 < 3:
        return []
    seg = []
    for y in range(h):
        cnt = sum(1 for x in range(x0, x1) if px[x, y] < dark)
        if cnt > (x1 - x0) * 0.8:
            seg.append(1 - y / h)
    out = []
    for v in seg:
        if out and out[-1] - v <= 0.004:
            out[-1] = (out[-1] + v) / 2
        else:
            out.append(v)
    return out


# ---------------------------------------------------------------- 网格

def _merge_vals(vals, gap):
    out = []
    for v in vals:
        if out and abs(v - out[-1][-1]) <= gap:
            out[-1].append(v)
        else:
            out.append([v])
    return [sum(g) / len(g) for g in out]


def grid_lines(path, dark=200):
    """检测表格网格线。返回 (竖线x列表, 行线y列表)，归一化、y 大在上。

    竖线全高扫描（列边界不被合并格打断）；行线在数字区条带内扫描
    （客户列有合并格会断线，数字区每行都有线）。
    """
    from PIL import Image
    im = Image.open(path).convert('L')
    w, h = im.size
    px = im.load()
    vx = []
    for x in range(w):
        cnt = sum(1 for y in range(0, h, 2) if px[x, y] < dark)
        if cnt > (h / 2) * 0.7:
            vx.append(x / w)
    vx = _merge_vals(vx, 4 / w) if vx else []
    if len(vx) >= 4:
        sx0, sx1 = vx[3], vx[-1]
    else:
        sx0, sx1 = 0.0, 1.0
    x0, x1 = int(sx0 * w), max(int(sx0 * w) + 8, int(sx1 * w))
    hy = []
    for y in range(h):
        cnt = sum(1 for x in range(x0, x1, 2) if px[x, y] < dark)
        if cnt > max(3, (x1 - x0) / 2 * 0.85):
            hy.append(1 - y / h)
    hy = _merge_vals(sorted(hy, reverse=True), 4 / h)
    return vx, hy


def _vision_text(path, level, langs=('en-US', 'zh-Hans')):
    """对图片文件跑一次 Vision OCR，返回 [(text, conf), ...]。

    langs 顺序有意义：英文优先时中文尾巴常被丢掉，裁中文片段时要 zh 优先。
    """
    import Vision
    from Foundation import NSURL
    handler = Vision.VNImageRequestHandler.alloc().initWithURL_options_(
        NSURL.fileURLWithPath_(path), None)
    out = []

    def cb(request, error):
        for o in (request.results() or []):
            t = o.topCandidates_(1)[0]
            out.append((str(t.string()).strip(), float(t.confidence())))

    req = Vision.VNRecognizeTextRequest.alloc().initWithCompletionHandler_(cb)
    req.setRecognitionLevel_(level)
    req.setRecognitionLanguages_(list(langs))
    req.setUsesLanguageCorrection_(False)
    handler.performRequests_error_([req], None)
    return out


def cell_ocr(im_rgb, box_norm):
    """裁剪一个单元格 → OCR。返回 (text, conf) 或 None。

    box_norm = (x0, y_up, x1, y_lo)，y 为 OCR 坐标（大在上），内部转像素。
    三级降级：原图 fast → 二值化 fast → 二值化方形 accurate。
    （孤立单个数字必须走第三级；黄色高亮底必须二值化。）
    """
    from PIL import Image
    W, H = im_rgb.size
    pad = 2
    px_top = int((1.0 - box_norm[1]) * H)      # y_up → 像素上边
    px_bot = int((1.0 - box_norm[3]) * H)      # y_lo → 像素下边
    box = (max(0, int(box_norm[0] * W) + pad),
           max(0, px_top + pad),
           min(W, int(box_norm[2] * W) - pad),
           min(H, max(px_bot - pad, px_top + 4)))
    if box[2] - box[0] < 4 or box[3] - box[1] < 4:
        return None
    c = im_rgb.crop(box)
    c = c.resize((c.width * 5, c.height * 5), Image.LANCZOS)
    g = c.convert('L')
    b = g.point(lambda v: 0 if v < 160 else 255)
    # 方形化：墨迹 bbox + 白边补正方形（针对单个数字）
    inv = b.point(lambda v: 255 - v)
    sq = None
    bbox = inv.getbbox()
    if bbox:
        x0, y0, x1, y1 = bbox
        m = 12
        crop = b.crop((max(0, x0 - m), max(0, y0 - m),
                       min(b.width, x1 + m), min(b.height, y1 + m)))
        s = max(crop.size) + 24
        sq = Image.new('L', (s, s), 255)
        sq.paste(crop, ((s - crop.width) // 2, (s - crop.height) // 2))
        sq = sq.resize((s * 4, s * 4), Image.LANCZOS)
    tmp = '/tmp/_osd_cell_%d.png' % os.getpid()
    variants = [c, b, sq] if sq is not None else [c, b]
    for i, v in enumerate(variants):
        v.convert('RGB').save(tmp)
        results = _vision_text(tmp, 0 if i < 2 else 1)
        results = [r for r in results if r[0]]
        if results:
            best = max(results, key=lambda r: len(r[0]))
            return best[0], best[1]
    return None


def zh_tail_fix(im_rgb, box_norm, eng_text):
    """产品名末尾的中文（如「+背包」）整格读不出时，裁右端 40% 用
    zh-Hans 优先引擎重识，按最长公共子串接合回 eng_text。

    实测：整格 fast+zh → 「…2+1J E」，裁出「背包」再识 → 「2+背包」。
    返回 (text, conf) 或 None（无中文 / 拼不上）。
    """
    from PIL import Image
    x0, y_up, x1, y_lo = box_norm
    right = (x0 + (x1 - x0) * 0.60, y_up, x1, y_lo)
    W, H = im_rgb.size
    pad = 2
    px_top = int((1.0 - y_up) * H)
    px_bot = int((1.0 - y_lo) * H)
    box = (max(0, int(right[0] * W) + pad), max(0, px_top + pad),
           min(W, int(x1 * W) - pad), min(H, max(px_bot - pad, px_top + 4)))
    if box[2] - box[0] < 4 or box[3] - box[1] < 4:
        return None
    c = im_rgb.crop(box)
    c = c.resize((c.width * 5, c.height * 5), Image.LANCZOS)
    tmp = '/tmp/_osd_zhfix_%d.png' % os.getpid()
    c.convert('RGB').save(tmp)
    # zh-Hans 必须放最前：英文优先时这个裁片会被读成「US」丢掉中文
    results = [r for r in _vision_text(tmp, 0, langs=('zh-Hans', 'en-US'))
               if r[0]]
    if not results:
        return None
    zh = max(results, key=lambda r: len(r[0]))[0].strip()
    if not any('\u4e00' <= ch <= '\u9fff' for ch in zh):
        return None                       # 右端没有中文，别乱拼
    from difflib import SequenceMatcher
    m = SequenceMatcher(None, eng_text, zh).find_longest_match(
        0, len(eng_text), 0, len(zh))
    if m.size < 2:
        return None
    merged = (eng_text[:m.a] + zh[m.b:]).strip()
    if merged == eng_text:
        return None
    return merged, 0.9                    # 拼上了就当高置信


def cell_num_candidates(im_rgb, box_norm):
    """数字格的多来源候选值：单格 fast、二值化 fast、方形二值化 accurate。

    某些字体（如小号 6/9）fast 会系统性误读，accurate on 方形二值化才对，
    所以两个都要收集，交给行内对账挑正确组合。
    """
    from PIL import Image
    W, H = im_rgb.size
    pad = 2
    px_top = int((1.0 - box_norm[1]) * H)
    px_bot = int((1.0 - box_norm[3]) * H)
    box = (max(0, int(box_norm[0] * W) + pad),
           max(0, px_top + pad),
           min(W, int(box_norm[2] * W) - pad),
           min(H, max(px_bot - pad, px_top + 4)))
    if box[2] - box[0] < 4 or box[3] - box[1] < 4:
        return []
    c = im_rgb.crop(box)
    c = c.resize((c.width * 5, c.height * 5), Image.LANCZOS)
    b = c.convert('L').point(lambda v: 0 if v < 160 else 255)
    sq = None
    bbox = b.point(lambda v: 255 - v).getbbox()
    if bbox:
        x0, y0, x1, y1 = bbox
        m = 12
        crop = b.crop((max(0, x0 - m), max(0, y0 - m),
                       min(b.width, x1 + m), min(b.height, y1 + m)))
        s = max(crop.size) + 24
        sq = Image.new('L', (s, s), 255)
        sq.paste(crop, ((s - crop.width) // 2, (s - crop.height) // 2))
        sq = sq.resize((s * 4, s * 4), Image.LANCZOS)
    tmp = '/tmp/_osd_cell_%d.png' % os.getpid()
    vals = []
    for img, level in ((c, 0), (b, 0), (sq, 1)):
        if img is None:
            continue
        img.convert('RGB').save(tmp)
        for t, _cf in _vision_text(tmp, level):
            t = t.replace(' ', '').replace(',', '').strip()
            if is_num(t):
                v = num(t)
                if v not in vals:
                    vals.append(v)
    return vals


def parse(path):
    blocks = ocr(path)
    vx, hl = grid_lines(path)
    if len(vx) < 6 or len(hl) < 6:
        raise ValueError('表格网格检测失败（竖线 %d、行线 %d），图片可能不完整'
                         % (len(vx), len(hl)))
    from PIL import Image
    im_rgb = Image.open(path).convert('RGB')

    from collections import Counter
    col_bounds = [(vx[i], vx[i + 1]) for i in range(len(vx) - 1)]

    def col_of_x(x):
        for i, (a, b) in enumerate(col_bounds):
            if a <= x < b:
                return i
        return len(col_bounds) - 1 if x >= col_bounds[-1][1] else 0

    for b in blocks:
        b['gi'] = col_of_x(b['x'])
    text_blocks = [b for b in blocks if not is_num(b['text'])]
    num_blocks = [b for b in blocks if is_num(b['text'])]

    # 产品列 = 文本块最多的网格列
    tc = Counter(b['gi'] for b in text_blocks)
    prod_gi = max(tc, key=lambda gi: (tc[gi], col_bounds[gi][0]))
    prod_x0, prod_x1 = col_bounds[prod_gi]

    # ---- 行 span（OCR 坐标，y 大在上；hl 已降序）----
    spans = [(hl[i], hl[i + 1]) for i in range(len(hl) - 1)]

    def blocks_in(a_y, b_y, pred=lambda b: True):
        return [b for b in blocks if b_y < b['y'] < a_y and pred(b)]

    rows, skipped = [], []
    for up, lo in spans:
        prod_bs = [b for b in blocks_in(up, lo)
                   if b['gi'] == prod_gi and b['conf'] >= CONF_FLOOR]
        nb = blocks_in(up, lo, lambda b: is_num(b['text']))
        gy = (up + lo) / 2
        if not prod_bs and len(nb) < 2:
            skipped.append({'up': up, 'lo': lo, 'y': gy,
                            'prod_bs': prod_bs, 'num_bs': nb})
            continue                               # 表头/空白/合计行
        rows.append({'up': up, 'lo': lo, 'y': gy,
                     'prod_bs': prod_bs, 'num_bs': nb})
    if not rows:
        raise ValueError('没有解析出数据行')

    # 合计行（有「合计/Total」字样或 garbled 后仍在数据区的明显合计文本）
    def row_totalish(r):
        txt = ' '.join(b['text'] for b in r['prod_bs']).lower()
        return bool(re.search(r'合计|总计|total', txt))

    total_val = None
    data_rows = []
    for r in rows:
        if row_totalish(r):
            nb = sorted(r['num_bs'], key=lambda b: -b['x'])
            if nb and total_val is None:
                total_val = num(nb[0]['text'])
            continue
        data_rows.append(r)
    nrow = len(data_rows)
    if not nrow:
        raise ValueError('没有解析出数据行')
    y_top = max(r['y'] for r in data_rows)
    issues = []

    # ---- 数字单元格：高置信块优先；低置信块/缺块 → 单格 OCR ----
    num_gis = [gi for gi in range(prod_gi + 1, len(col_bounds))]

    def cell_value(r, gi):
        """返回 (值, 来源)，来源 'block'/'cell'/None。"""
        a, b = col_bounds[gi]
        blk = None
        for nb in r['num_bs']:
            if a <= nb['x'] < b:
                blk = nb
                break
        if blk is not None and blk['conf'] >= 0.6:
            return num(blk['text']), 'block'
        got = cell_ocr(im_rgb, (a, r['up'], b, r['lo']))
        if got:
            t = got[0].replace(' ', '').replace(',', '').strip()
            if is_num(t):
                return num(t), 'cell'
        if blk is not None:
            return num(blk['text']), 'block'
        return None, None

    grid, gsrc = {}, {}
    for ri, r in enumerate(data_rows):
        for gi in num_gis:
            grid[(ri, gi)], gsrc[(ri, gi)] = cell_value(r, gi)

    # 数字列按填充率分档；组合搜索只在稠密列里做
    fill = {gi: sum(1 for ri in range(nrow) if grid[(ri, gi)] is not None)
            for gi in num_gis}
    dense_gis = [gi for gi in num_gis if fill[gi] >= max(3, int(nrow * 0.6))]

    def gv(ri, gi):
        return grid[(ri, gi)]

    # 数量 × 单价 == 金额（组合搜索，按命中率+列距择优）
    best = None
    for ugi in dense_gis:
        for agi in dense_gis:
            if col_bounds[agi][0] <= col_bounds[ugi][0]:
                continue
            for qgi in dense_gis:
                if col_bounds[qgi][0] >= col_bounds[ugi][0]:
                    continue
                hit = 0
                for ri in range(nrow):
                    q, u, a = gv(ri, qgi), gv(ri, ugi), gv(ri, agi)
                    if q is not None and u is not None and a is not None \
                            and abs(q * u - a) <= max(0.5, a * 0.005):
                        hit += 1
                if hit >= max(3, int(nrow * 0.8)):
                    cand = (-hit, abs(col_bounds[qgi][0] - col_bounds[ugi][0]),
                            qgi, ugi, agi)
                    if best is None or cand < best:
                        best = cand
    if not best:
        raise ValueError('无法定位 数量×单价==金额 的列组合，图片格式可能不认识')
    _, _, qgi, ugi, agi = best
    # 数量列取单价列左侧、填充率合格的最后一列（已签收待回款数量）
    left = [gi for gi in dense_gis if col_bounds[gi][1] <= col_bounds[ugi][0]]
    qty_gi = max(left, key=lambda gi: col_bounds[gi][0]) if left else qgi

    # 待回款 / 已转款列 = 最右、次右的稀疏数字列（osd 至少 1 个值）
    sparse_gis = sorted([gi for gi in num_gis if 0 < fill[gi] < max(3, int(nrow * 0.6))
                         and col_bounds[gi][0] > col_bounds[agi][0]],
                        key=lambda gi: col_bounds[gi][0])
    osd_gi = sparse_gis[-1] if sparse_gis else None
    paid_gi = sparse_gis[-2] if len(sparse_gis) >= 2 else None
    if osd_gi is None:
        raise ValueError('找不到「已签收待回款金额」列')

    # ---- 行内对账：qty×单价 ≠ 金额 的行，收集各来源候选值重试 ----
    def num_candidates(r, gi):
        """一个数字格的所有候选值：块、单格fast、方形二值化accurate。"""
        a, b = col_bounds[gi]
        vals = []
        for nb in r['num_bs']:
            if a <= nb['x'] < b:
                vals.append(num(nb['text']))
        cands = cell_num_candidates(im_rgb, (a, r['up'], b, r['lo']))
        for v in cands:
            if v not in vals:
                vals.append(v)
        return vals

    fixed = 0
    for ri, r in enumerate(data_rows):
        q, u, a = gv(ri, qty_gi), gv(ri, ugi), gv(ri, agi)
        if q is None or u is None or a is None:
            continue
        if abs(q * u - a) <= max(0.5, a * 0.005):
            continue
        opts = [num_candidates(r, gi) for gi in (qty_gi, ugi, agi)]
        for gi in (qty_gi, ugi, agi):
            if grid[(ri, gi)] not in opts[(qty_gi, ugi, agi).index(gi)]:
                opts[(qty_gi, ugi, agi).index(gi)].append(grid[(ri, gi)])
        done = False
        for q2 in opts[0]:
            for u2 in opts[1]:
                for a2 in opts[2]:
                    if abs(q2 * u2 - a2) <= max(0.5, a2 * 0.005):
                        grid[(ri, qty_gi)], grid[(ri, ugi)], grid[(ri, agi)] = q2, u2, a2
                        fixed += 1
                        done = True
                        break
                if done:
                    break
            if done:
                break
    if fixed:
        issues.append('%d 行的数字经多来源对账修正，请复核' % fixed)

    # 合计兜底：skipped 的底部 span（客户区以下）在待回款列里的值
    if total_val is None:
        bot_lim = min(r['y'] for r in data_rows) - 0.02
        for r in skipped:
            if r['y'] > bot_lim:
                continue
            a, b = col_bounds[osd_gi]
            got = cell_ocr(im_rgb, (a, r['up'], b, r['lo']))
            if got:
                t = got[0].replace(' ', '').replace(',', '').strip()
                if is_num(t):
                    total_val = num(t)
                    break

    # 编码识别
    def is_pi_code(s):
        return bool(re.match(r'^[A-Za-z]{1,4}-\d{2,}[A-Za-z0-9-]*$', s))

    def is_po_code(s):
        return s.isdigit() and len(s) >= 5

    def is_code(s):
        return is_pi_code(s) or is_po_code(s)

    # PO / PI 正则（O/0 混淆容忍：P013555 == PO13555）
    po_re = re.compile(r'\bP[O0]\s*\d{4,}\b', re.I)
    pi_re = re.compile(r'\b[A-Za-z]{1,4}-\d{4,}(?:[-\d]+)*', re.I)

    def norm_po(s):
        return re.sub(r'^P[O0]', 'PO', s.replace(' ', '').upper())

    # ---- 每行 PO / PI：编码块按 y 落到 PI 列的合并格范围里（在 span_of 定义后执行）----
    code_blocks = []
    for b in text_blocks:
        if b['y'] > y_top + 0.03 or b['conf'] < CONF_FLOOR:
            continue
        t = b['text'].strip()
        if po_re.search(t) or pi_re.search(t) or is_code(t):
            code_blocks.append(b)
    # 纯数字 PO（如纯数字 PO 101911）会被 is_num 归进 num_blocks，
    # 在 text_blocks 里找不到 → 从产品列左侧的数字块补收
    for b in num_blocks:
        if b['y'] > y_top + 0.03 or b['conf'] < CONF_FLOOR:
            continue
        t = b['text'].strip()
        if is_po_code(t) and b['gi'] < prod_gi:
            code_blocks.append(b)

    # 客户名 = 客户列（产品列左侧第一个有文本的网格列）里的文本块，
    # 剥掉粘连的 PO/PI 编码；纯编码块不是客户名
    cust_gi = None
    for gi in range(prod_gi):
        if any(b['gi'] == gi and b['conf'] >= CONF_FLOOR for b in text_blocks):
            cust_gi = gi
            break
    if cust_gi is not None:
        ca, cb = col_bounds[cust_gi]
        name_raw = [b for b in text_blocks
                    if ca <= b['x'] < cb and b['conf'] >= CONF_FLOOR
                    and b['y'] <= y_top + 0.03]
    else:
        name_raw = [b for b in text_blocks
                    if b['x'] < prod_x0 - 0.05 and b['conf'] >= CONF_FLOOR
                    and b['y'] <= y_top + 0.03]
    name_blocks = []
    for b in sorted(name_raw, key=lambda b: -b['y']):
        t = b['text'].strip()
        t2 = po_re.sub('', pi_re.sub('', t)).strip(' -–|')
        has_code = bool(po_re.search(t) or pi_re.search(t) or is_code(t))
        if not t2 or (has_code and not t2):
            continue
        b = dict(b)
        b['text'] = t2
        name_blocks.append(b)
    if not name_blocks:
        raise ValueError('找不到客户名')

    L_cust = vlines(path, min(b['x0'] for b in name_blocks) - 0.005,
                    max(b['x1'] for b in name_blocks) + 0.005)
    geo_fallback = len(L_cust) < 2

    def span_of(y, L):
        upper = min([l for l in L if l > y + 0.006], default=1e9)
        lower = max([l for l in L if l < y - 0.006], default=-1e9)
        return (round(upper, 3), round(lower, 3))

    if not geo_fallback:
        span_map = {}
        for i, b in enumerate(name_blocks):
            span_map.setdefault(span_of(b['y'], L_cust), i)

        def cust_idx(y):
            return span_map.get(span_of(y, L_cust))
    else:
        issues.append('未检测到表格线，客户块边界按几何中点推断，需人工核对')
        ys = [b['y'] for b in name_blocks]
        bounds = [1e9]
        for i in range(len(ys) - 1):
            bounds.append((ys[i] + ys[i + 1]) / 2)
        bounds.append(-1e9)

        def cust_idx(y):
            for bi in range(len(ys)):
                if bounds[bi] > y > bounds[bi + 1]:
                    return bi
            return None

    customers = [{'name': b['text'], 'po': '', 'pi': '', 'rows': []}
                 for b in name_blocks]

    # 每行 PO / PI：编码块按 y 落到 PI 列的合并格范围；同时给客户级默认值
    row_po, row_pi = {}, {}
    if code_blocks:
        cc = Counter(b['gi'] for b in code_blocks
                     if col_bounds[b['gi']][1] <= prod_x0)
        pi_gi = cc.most_common(1)[0][0] if cc else None
        L_pi = vlines(path, col_bounds[pi_gi][0] - 0.004,
                      col_bounds[pi_gi][1] + 0.004) if pi_gi is not None else []
        for b in sorted(code_blocks, key=lambda b: -b['y']):
            t = b['text'].strip()
            po_m, pi_m = po_re.search(t), pi_re.search(t)
            if not po_m and not pi_m and not is_code(t):
                continue
            bi = cust_idx(b['y'])
            if pi_gi is not None and len(L_pi) >= 2 \
                    and col_bounds[b['gi']][1] <= prod_x0 and bi is not None:
                up, lo = span_of(b['y'], L_pi)
                rs = [ri for ri, r in enumerate(data_rows)
                      if lo < r['y'] < up and cust_idx(r['y']) == bi]
            else:
                # 粘连进产品列的编码块：归属 y 最近的行
                ri0 = min(range(nrow),
                          key=lambda ri: abs(data_rows[ri]['y'] - b['y']))
                rs = [ri0]
            if not rs:
                continue
            for ri in rs:
                if po_m:
                    row_po[ri] = norm_po(po_m.group(0))
                if pi_m:
                    row_pi[ri] = pi_m.group(0).strip().rstrip('-').upper()
            if is_po_code(t) and rs[0] not in row_po:
                row_po[rs[0]] = t
            if bi is not None:
                if not customers[bi]['po'] and (po_m or is_po_code(t)):
                    customers[bi]['po'] = row_po.get(rs[0], '')
                if not customers[bi]['pi'] and pi_m:
                    customers[bi]['pi'] = row_pi.get(rs[0], '')

    # 数据行 → 客户块 + 单元格值
    cust_bottom = min(b['y'] for b in name_blocks)
    for ri, r in enumerate(data_rows):
        bi = cust_idx(r['y'])
        if bi is None:
            if r['y'] < cust_bottom - 0.02:
                # 客户区以下的行 = 合计行
                v = gv(ri, osd_gi)
                if v is not None and total_val is None:
                    total_val = v
                continue
            issues.append('y=%.3f 的数据行归不进任何客户块' % r['y'])
            continue
        # 产品名：优先本行产品列文本块（剥掉粘连的编码），缺失或低置信则单格 OCR
        # （整图 fast OCR 对小号中文不稳：「+背包」会被读成「+1J E」，
        #  单格裁剪放大 + zh-Hans 引擎更可靠）
        prod_txt, conf = '', 0.0
        if r['prod_bs']:
            pb = max(r['prod_bs'], key=lambda b: len(b['text']))
            prod_txt = po_re.sub('', pi_re.sub('', pb['text'])).strip(' -–')
            conf = pb['conf']
        if not prod_txt or conf < 0.75:
            got = cell_ocr(im_rgb, (prod_x0, r['up'], prod_x1, r['lo']))
            if got and (not prod_txt or got[1] > conf):
                prod_txt, conf = got[0], got[1]
            if prod_txt and conf < 0.75:
                fixed = zh_tail_fix(im_rgb, (prod_x0, r['up'], prod_x1, r['lo']),
                                    prod_txt)
                if fixed:
                    prod_txt, conf = fixed
        customers[bi]['rows'].append({
            'product': prod_txt,
            'conf': round(conf, 2),
            'qty': gv(ri, qty_gi),
            'price': gv(ri, ugi),
            'amount': gv(ri, agi),
            'paid': gv(ri, paid_gi) if paid_gi is not None else None,
            'osd_amount': gv(ri, osd_gi),
            'po': row_po.get(ri, customers[bi]['po']),
            'pi': row_pi.get(ri, customers[bi]['pi']),
        })

    return {'customers': customers, 'total': total_val, 'issues': issues}


# ---------------------------------------------------------------- 校验

def validate(data):
    issues = list(data.get('issues') or [])
    for c in data['customers']:
        sum_amt = sum(r['amount'] or 0 for r in c['rows'])
        sum_paid = sum(r.get('paid') or 0 for r in c['rows'])
        sum_osd = sum(r['osd_amount'] or 0 for r in c['rows'])
        for r in c['rows']:
            if r['qty'] and r['price'] and r['amount']:
                if abs(r['qty'] * r['price'] - r['amount']) > max(0.5, r['amount'] * 0.005):
                    issues.append('「%s」%s：qty×单价 ≠ 行金额（%s×%s≠%s）'
                                  % (c['name'], r['product'], r['qty'], r['price'], r['amount']))
            if r['conf'] < 0.45:
                issues.append('「%s」产品名无法可靠识别（conf=%s）：%s —— 需人工确认'
                              % (c['name'], r['conf'], r['product']))
            elif r['conf'] < 0.6:
                issues.append('「%s」产品名置信度低（%s）：%s'
                              % (c['name'], r['conf'], r['product']))
        # 账款口径强校验（规则 §5.2）：Σ明细 − Σ已转款 == 整单余额
        if sum_osd and any(r.get('paid') for r in c['rows']):
            expect = sum_amt - sum_paid
            if abs(expect - sum_osd) > max(0.5, sum_osd * 0.005):
                issues.append('「%s」账款不平：明细 %s − 已转款 %s = %s ≠ 余额 %s'
                              % (c['name'], sum_amt, sum_paid, expect, sum_osd))
        c['_sum_amount'] = sum_amt
        c['_sum_paid'] = sum_paid
        c['_sum_osd'] = sum_osd
    if data.get('total'):
        s = sum(c['_sum_osd'] for c in data['customers'])
        if abs(s - data['total']) > 0.5:
            issues.append('各客户待回款合计 %s ≠ 图上总计 %s' % (s, data['total']))
    return issues


def merged_or_perrow(cust):
    """PI 明细小计 == PI 待回款 → 逐行；否则整单合并（规则 §4.3/§4.2）。"""
    osd_vals = [r['osd_amount'] for r in cust['rows'] if r['osd_amount']]
    if not osd_vals:
        return 'none'
    if len(osd_vals) == 1:
        pi_sum = sum(r['amount'] or 0 for r in cust['rows'])
        if abs(pi_sum - osd_vals[0]) <= max(0.5, osd_vals[0] * 0.005):
            return 'perrow'
        return 'merged'
    return 'perrow'


# ---------------------------------------------------------------- 主流程

def preview(data, issues):
    print('解析出 %d 个客户，%d 行明细，图上合计 %s'
          % (len(data['customers']),
             sum(len(c['rows']) for c in data['customers']),
             data['total']))
    for c in data['customers']:
        mode = merged_or_perrow(c)
        mode_txt = {'perrow': '逐行', 'merged': '整单合并', 'none': '⚠️ 无金额'}[mode]
        print()
        print('▍%s  PO=%s  PI=%s  明细=%s 已转款=%s 余额=%s  [%s]'
              % (c['name'], c['po'] or '—', c['pi'] or '—',
                 c['_sum_amount'], c.get('_sum_paid') or 0,
                 c['_sum_osd'], mode_txt))
        for r in c['rows']:
            flag = '' if r['conf'] >= 0.6 else '  ⚠️低置信'
            print('   %-42s qty=%-5s 单价=%-9s 金额=%-10s 待回款=%s  PO/PI=%s/%s%s'
                  % (r['product'][:42], r['qty'], r['price'],
                     r['amount'],
                     ('$%,.2f'.replace(',', '') % r['osd_amount']).replace('$', '$')
                     if r['osd_amount'] else '—',
                     r.get('po') or '—', r.get('pi') or '—', flag))
    if issues:
        print()
        print('⚠️ 异常 %d 项：' % len(issues))
        for s in issues:
            print('   · %s' % s)
    else:
        print()
        print('✅ 校验全部通过')


def name_variants(s):
    """OCR 常见形近字混淆的候选变体（5↔s、0↔o、1↔l、8↔b）。"""
    base = norm_name(s)
    outs = {base}
    for a, b in (('5', 's'), ('0', 'o'), ('1', 'l'), ('8', 'b')):
        outs |= {x.replace(a, b) for x in list(outs)}
    return outs


def resolve_customer(name, known):
    """图上客户名 → CRM 正式名。变体形近字 + 唯一子串别名。"""
    for v in name_variants(name):
        if v in known:
            return known[v]
    hits = [nm for k, nm in known.items() if len(v) >= 3 and v in k]
    return hits[0] if len(hits) == 1 else None


def apply(data, keep_missing=False):
    """以图为准**整表**更新：图内客户全量替换，图外客户视为已结清并清除。

    ⚠️ 语义（Jerry 2026-11-01 定）：待回款明细表是「最新状态快照」，不是累计流水。
    后端《已签收未回款订单明细》里没出现的客户 = 已经还清，不该继续留在表里。

    keep_missing=True 时退回「只替换图内客户、图外不动」，仅用于确认这张图是
    局部截图的场合。写前一律自动备份。
    """
    import dbx
    known = known_customers()
    for c in data['customers']:
        official = resolve_customer(c['name'], known)
        if official is None:
            print('❌ 未知客户「%s」，已取消写库（请先确认客户名）。' % c['name'])
            return False
        if official != c['name']:
            print('   客户名标准化：%s → %s' % (c['name'], official))
            c['name'] = official

    snap = dbx.query(OSD_DB, page_size=500).get('results') or []
    bak = os.path.join(BACKUP_DIR, 'backup_osd_%s.json'
                       % datetime.now().strftime('%Y%m%d_%H%M%S'))
    with open(bak, 'w', encoding='utf-8') as fh:
        json.dump(snap, fh, ensure_ascii=False, indent=1)

    # 图内客户正式名集合；库内按正式名归并（兼容旧写法）
    in_pic = {c['name'] for c in data['customers']}
    cust_rows = {}
    for r in snap:
        raw = str(r.get('客户') or '').strip()
        cust_rows.setdefault(resolve_customer(raw, known) or raw, []).append(r)

    missing = {k: v for k, v in cust_rows.items() if k not in in_pic}
    if missing and keep_missing:
        print('   --keep-missing：保留图外客户 %d 个（%s）'
              % (len(missing), '、'.join(sorted(missing))))
        missing = {}
    removed = 0
    for k in sorted(missing):
        dbx.delete(OSD_DB, [r['record_id'] for r in missing[k]])
        removed += len(missing[k])
        print('   「%s」图内未出现 → 视为已结清，清除 %d 行' % (k, len(missing[k])))
    if missing and len(in_pic) <= 1 and len(missing) >= 2:
        print('   ⚠️ 图内只有 1 个客户却清掉 %d 个 —— 若这张图截不全，用备份 %s 回滚'
              % (len(missing), os.path.basename(bak)))

    added = 0
    for c in data['customers']:
        # 旧行按「解析为同一正式客户」匹配（兼容 旧写法）
        old = [r for r in snap
               if resolve_customer(str(r.get('客户') or ''), known) == c['name']]
        if old:
            dbx.delete(OSD_DB, [r['record_id'] for r in old])
            print('   「%s」删除旧行 %d' % (c['name'], len(old)))
        payload = []
        for r in c['rows']:
            props = {'客户': {'text': c['name']},
                     'PO': {'text': r.get('po') or c['po'] or ''},
                     'PI编号': {'text': r.get('pi') or c['pi'] or ''},
                     '产品名称': {'text': r['product'] or ''}}
            if r.get('qty') is not None:
                props['数量'] = {'number': r['qty']}
            if r.get('price') is not None:
                props['单价'] = {'currency': r['price']}
            if r.get('osd_amount') is not None:
                props['待回款金额'] = {'currency': r['osd_amount']}
            payload.append(props)
        n = dbx.add(OSD_DB, payload)
        added += n if isinstance(n, int) else len(payload)
        print('   「%s」写入 %d 行' % (c['name'], len(payload)))
    print('已备份 %d 条 → %s' % (len(snap), os.path.basename(bak)))
    print('✅ 写库完成：原有 %d 行（%d 客户）→ 清除 %d 行（%d 客户，视为已结清）'
          '→ 写入 %d 行（%d 客户）'
          % (len(snap), len(cust_rows), removed, len(missing), added,
             len(data['customers'])))
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('image')
    ap.add_argument('--json', action='store_true')
    ap.add_argument('--apply', action='store_true')
    ap.add_argument('--keep-missing', action='store_true',
                    help='图里没出现的客户保留不动（默认视为已结清并清除）；'
                         '仅在确认这张图是局部截图时使用')
    a = ap.parse_args()

    data = parse(a.image)
    issues = validate(data)
    if a.json:
        out = {'customers': [{k: v for k, v in c.items()
                              if not k.startswith('_')} for c in data['customers']],
               'total': data['total'], 'issues': issues}
        print(json.dumps(out, ensure_ascii=False, indent=1))
        return 0
    preview(data, issues)
    if a.apply:
        fatal = [i for i in issues if '不平' in i or '归不进' in i
                 or '没有' in i or '未检测' in i or '无法可靠识别' in i]
        if fatal:
            print('\n⛔ 存在未解决的异常，拒绝写库：')
            for s in fatal:
                print('   · %s' % s)
            return 1
        print()
        return 0 if apply(data, keep_missing=a.keep_missing) else 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
