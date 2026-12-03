# -*- coding: utf-8 -*-
"""库存 SKU 映射（2026-11-23 新增，Jerry 要求库存表加 SKU 字段）。

唯一事实源：通用报价表 `sZIhhk2Ygvup8aizFSxqG6` 的「SKU」列
（由 `base_quote_lib.py` 从腾讯文档《Drones报价表总表》B 列回流）。

匹配逻辑**复用** `build_quote_image_v2.py` 的 `ALIAS` / `match_product()`，
不另建别名表 —— 报价图那边加一个别名，这里自动跟着生效，避免两套映射分叉。

口径与边界：
  - 型号带 `*N`（每箱 N 个）先 strip_star 再匹配，如「M4系列电池*24」→「M4系列电池」。
  - 腾讯文档 B 列为空的产品（当前 16 条）→ 返回空字符串，绝不臆造 SKU；
    页面显示「—」，另出「待补 SKU 清单」交 Jerry 补值。
  - 报价总表没有对应条目的套装/配件 → 同样返回空，不猜、不拿相似型号顶替。
"""
import base_quote_lib as BQ
import build_quote_image_v2 as Q

INV_DB = 'MBjGrKW7bzSzgA8xtPrtN9'

_cache = None


def _build():
    """返回 (产品名 → SKU, 供 match_product 用的 pricelist)。"""
    sku_by_name, pricelist = {}, []
    for r in BQ.all_rows():
        name = str(r.get('产品名') or '').strip()
        if not name:
            continue
        pricelist.append({'name': name})
        sku = str(r.get('SKU') or '').strip()
        if sku:
            sku_by_name[name] = sku
    return sku_by_name, pricelist


def refresh():
    """SKU 源更新后（如 quote-sync）手动清缓存。"""
    global _cache
    _cache = _build()
    return len(_cache[0])


def lookup(model):
    """库存产品型号 → SKU；匹配不到或源数据缺 SKU 时返回 ''。"""
    global _cache
    if _cache is None:
        _cache = _build()
    sku_by_name, pricelist = _cache
    target = Q.match_product(str(model or ''), pricelist)
    if not target:
        return ''
    return sku_by_name.get(target, '')


def target_name(model):
    """匹配到的报价总表产品名（用于待补清单 / 异常反馈），未匹配返回 ''。"""
    global _cache
    if _cache is None:
        _cache = _build()
    return Q.match_product(str(model or ''), _cache[1]) or ''


def missing_products():
    """腾讯文档源 SKU 为空的产品清单（按通用报价表当前状态）。"""
    global _cache
    if _cache is None:
        _cache = _build()
    _, pricelist = _cache
    have = set(_cache[0])
    return [p['name'] for p in pricelist if p['name'] not in have]


if __name__ == '__main__':
    import sys
    if len(sys.argv) > 1:
        for m in sys.argv[1:]:
            print('%-46s → %-52s %s' % (m, target_name(m) or '(未匹配)', lookup(m) or '—'))
    else:
        print('SKU 源可映射产品: %d 条' % len(_build()[0]))
        print('源数据缺 SKU 的产品: %d 条' % len(missing_products()))
        for n in missing_products():
            print('  -', n)
