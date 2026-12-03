#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""一键初始化：建 14 张空表（不写入任何业务数据）。

    python3 scripts/init_db.py
    python3 scripts/init_db.py --force     # 先清掉已有数据再重建
"""
import argparse
import os
import sys

PKG = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(PKG, 'src'))

import config          # noqa: E402
import local_db        # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--force', action='store_true', help='清空所有表的数据')
    a = ap.parse_args()

    config.ensure_dirs()
    local_db.init_db(verbose=False)
    if a.force:
        for t in local_db.all_tables():
            local_db.purge(t['id'])
        print('已清空全部表数据')
    print('数据库：%s' % config.DB_PATH)
    print('%-6s %-26s %-24s %6s %6s' %
          ('key', '表名', 'database_id', '字段', '行数'))
    for t in local_db.all_tables():
        print('%-6s %-26s %-24s %6d %6d' %
              (t['key'], t['name'], t['id'], len(t['fields']),
               local_db.count(t['id'])))
    print('\n下一步：')
    print('  1) 把自有数据放进 data/import/<表key>.csv，然后 python3 scripts/import_data.py')
    print('  2) 或直接在页面里录入：python3 web/serve.py')


if __name__ == '__main__':
    main()
