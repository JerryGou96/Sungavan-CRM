# -*- coding: utf-8 -*-
"""库存表 SKU 回填（幂等，可反复跑）。

用法：
    python3 backfill_inv_sku.py            # 试算，只打印不写库
    python3 backfill_inv_sku.py --apply    # 实际写入

只写「能匹配到 SKU」的行；匹配不到的行保持原值不动（不臆造、不清空）。
腾讯文档源补齐 SKU 并跑完 quote-sync 后，重跑本脚本即可补上新增的 SKU。
"""
import collections
import sys

import dbx
import sku_lib


def raw_rows():
    """分页拉全部库存记录（资料库 query 单页上限 200）。"""
    out, cursor = [], None
    for _ in range(20):
        p = {'database_id': sku_lib.INV_DB, 'page_size': 500}
        if cursor:
            p['start_cursor'] = cursor
        r = dbx.call('query_database_record', p)
        out.extend(r.get('results') or [])
        if not r.get('has_more') or not r.get('next_cursor'):
            break
        cursor = r.get('next_cursor')
    return [dict((r.get('properties') or r), record_id=r.get('record_id')) for r in out]


def main():
    apply = '--apply' in sys.argv
    rows = raw_rows()
    patches, unchanged, missing = [], 0, collections.Counter()
    for r in rows:
        model = str(r.get('产品型号') or '')
        sku = sku_lib.lookup(model)
        cur = str(r.get('SKU') or '').strip()
        if not sku:
            missing[model + ('  → ' + sku_lib.target_name(model)
                             if sku_lib.target_name(model) else '  → 未匹配产品')] += 1
            continue
        if cur == sku:
            unchanged += 1
            continue
        patches.append({'record_id': r.get('record_id'),
                        'properties': {'SKU': {'text': sku}}})
        print('  %-52s → %s%s' % (model[:52], sku, ' (覆盖旧值 %s)' % cur if cur else ''))

    print('\n库存总行数: %d | 本次写入 %d | 已是最新 %d | 无 SKU 可填 %d'
          % (len(rows), len(patches), unchanged, sum(missing.values())))
    if missing:
        print('\n--- 无 SKU 可填的型号（不改动，留空）---')
        for k, v in missing.most_common():
            print('  %-76s %d 行' % (k[:76], v))
    if not apply:
        print('\n[试算] 未写库。确认后加 --apply 执行。')
        return
    ok = dbx.update(sku_lib.INV_DB, patches)
    print('\n✅ 实际写入 %d / %d 条' % (ok, len(patches)))


if __name__ == '__main__':
    main()
