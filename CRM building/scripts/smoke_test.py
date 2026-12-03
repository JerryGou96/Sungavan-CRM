#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""端到端冒烟测试：不启动 Web 服务，直接验证数据层 / 适配层 / 本地报价 CLI / 模块导入。

    python3 scripts/smoke_test.py

用临时数据库，不污染 data/crm.sqlite3。
"""
import json
import os
import subprocess
import sys
import tempfile

PKG = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(PKG, 'src')
sys.path.insert(0, SRC)

_tmp = tempfile.mkdtemp(prefix='crm_smoke_')
os.environ['CRM_DB_PATH'] = os.path.join(_tmp, 'smoke.sqlite3')
os.environ['CRM_QUOTE_CSV'] = os.path.join(_tmp, 'quote.csv')

import config          # noqa: E402
import local_db        # noqa: E402
import dbx             # noqa: E402

ok = fail = 0


def check(label, cond, extra=''):
    global ok, fail
    if cond:
        ok += 1
        print('  ✅ %s %s' % (label, extra))
    else:
        fail += 1
        print('  ❌ %s %s' % (label, extra))


def main():
    print('CRM 独立版冒烟测试\n')

    # 1. 初始化
    local_db.init_db(verbose=False)
    tables = local_db.all_tables()
    check('14 张表结构加载', len(tables) == 14, '(实际 %d)' % len(tables))
    check('SQLite 文件生成', os.path.exists(config.DB_PATH))

    # 2. 写入包装值 -> 读扁平值
    cid = tables[0]['id']
    n = dbx.add(cid, [{'客户名称': {'text': '冒烟测试客户'},
                       '累计成交金额': {'currency': 100}}])
    check('dbx.add 写入', n == 1)
    r = dbx.query(cid, 10)
    check('query 返回扁平值',
          r['results'][0].get('客户名称') == '冒烟测试客户' and
          r['results'][0].get('累计成交金额') == 100,
          str(r['results'][0])[:100])

    # 3. 分页
    dbx.add(cid, [{'客户名称': 'C%d' % i} for i in range(5)])
    p1 = dbx.query(cid, 2)
    check('分页 hasMore/nextCursor',
          p1['hasMore'] and p1['nextCursor'] == '2')
    check('query_all 取全表', len(dbx.query_all(cid)) == 6)

    # 4. update / purge
    rid = r['results'][0]['record_id']
    check('dbx.update', dbx.update(cid, [{'record_id': rid,
                                          'properties': {'备注': '已改'}}]) == 1)
    check('dbx.purge', dbx.purge(cid) == 6 and local_db.count(cid) == 0)

    # 5. schema / select 选项脱敏
    sch = local_db.get_schema(tables[1]['id'])
    sel = next((p for p in sch['properties'] if p['name'] == '关联客户'), None)
    check('getSchema 含 select.options',
          bool(sel and sel['config']['options']))
    check('选项已脱敏',
          all('示例' in o['text'] for o in sel['config']['options']),
          str([o['text'] for o in sel['config']['options']][:3]))

    # 6. 本地腾讯文档兼容 CLI
    cli = os.path.join(SRC, 'tdoc_local.py')
    p = subprocess.run([sys.executable, cli, 'tdoc_call', 'sheet-mcp',
                        'get_cell_data', '{}'],
                       capture_output=True, text=True, cwd=SRC)
    try:
        obj = json.loads(p.stdout)
        inner = json.loads(obj['result']['content'][0]['text'])
        check('tdoc_local get_cell_data', 'csv_data' in inner and
              len(inner['csv_data']) > 0)
    except Exception as e:
        check('tdoc_local get_cell_data', False, str(e))

    # 7. 核心模块可导入
    mods = ['crm_cli', 'daily_sync', 'build_quote_image_v2', 'price_lib',
            'base_quote_lib', 'unfulfilled_lib', 'assistant_lib', 'sku_lib',
            'osd_image', 'osd_import', 'backfill_inv_sku']
    bad = []
    for m in mods:
        try:
            __import__(m)
        except Exception as e:
            bad.append('%s: %s' % (m, str(e)[:80]))
    check('核心模块 import', not bad, ('失败: ' + '; '.join(bad)) if bad else
          '(%d 个)' % len(mods))

    # 8. 页面可注入
    sys.path.insert(0, os.path.join(PKG, 'web'))
    import serve
    html = serve.build_html()
    check('页面注入 SDK shim', '/sdk_shim.js' in html and
          '__SMART_PAGE__' not in html.split('<script src="/sdk_shim.js">')[0][:200])

    print('\n结果：%d 通过 / %d 失败' % (ok, fail))
    return 1 if fail else 0


if __name__ == '__main__':
    sys.exit(main())
