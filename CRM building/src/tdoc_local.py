#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""本地「腾讯文档报价总表」兼容 CLI。

原系统通过 WorkBuddy 腾讯文档插件访问在线表格；本地版改为读写一份 CSV，
但**保持完全相同的命令行与返回结构**，因此 build_quote_image_v2.py /
base_quote_lib.py / assistant_lib.py 的逻辑一行都不用改。

用法（由脚本内部调用，一般无需手工执行）：
    python3 tdoc_local.py tdoc_call sheet-mcp get_cell_data '<json args>'
    python3 tdoc_local.py tdoc_call sheet-mcp set_range_value '<json args>'
"""
import csv
import io
import json
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import config

TEMPLATE = os.path.join(config.PKG_DIR, 'data', 'templates',
                        'quote_prices.example.csv')


def _ensure_csv():
    if not os.path.exists(config.QUOTE_CSV):
        config.ensure_dirs()
        if os.path.exists(TEMPLATE):
            shutil.copyfile(TEMPLATE, config.QUOTE_CSV)
        else:
            # 5 行前置 + 第 5 行表头（与腾讯文档导出结构一致）
            with open(config.QUOTE_CSV, 'w', encoding='utf-8', newline='') as f:
                w = csv.writer(f)
                w.writerow(['报价表总表'])
                for _ in range(3):
                    w.writerow([])
                w.writerow(['产品名', 'SKU', 'EAN', '价格', '最低售价',
                            '每箱数量', '产品类别'])
    return config.QUOTE_CSV


def _raw():
    with open(_ensure_csv(), encoding='utf-8') as f:
        return f.read()


def _wrap(obj):
    return {'result': {'content': [{'type': 'text',
                                    'text': json.dumps(obj, ensure_ascii=False)}]}}


def get_cell_data(args):
    return _wrap({'csv_data': _raw()})


def set_range_value(args):
    vals = args.get('values') or []
    rows = list(csv.reader(io.StringIO(_raw())))
    for v in vals:
        try:
            r = int(v.get('row', 0))
            c = int(v.get('col', 0))
        except (TypeError, ValueError):
            continue
        while len(rows) <= r:
            rows.append([])
        while len(rows[r]) <= c:
            rows[r].append('')
        value = v.get('string_value')
        if value is None:
            value = v.get('number_value', '')
        rows[r][c] = '' if value is None else str(value)
    buf = io.StringIO()
    csv.writer(buf, lineterminator='\n').writerows(rows)
    with open(_ensure_csv(), 'w', encoding='utf-8', newline='') as f:
        f.write(buf.getvalue())
    return _wrap({'success': True, 'updated_cells': len(vals),
                  'target': os.path.basename(config.QUOTE_CSV)})


TOOLS = {'get_cell_data': get_cell_data,
         'set_range_value': set_range_value}


def main():
    # argv: tdoc_call sheet-mcp <tool> <json-args>
    argv = sys.argv[1:]
    tool = argv[2] if len(argv) > 2 else ''
    raw_args = argv[3] if len(argv) > 3 else '{}'
    try:
        args = json.loads(raw_args)
    except ValueError:
        args = {}
    fn = TOOLS.get(tool)
    if not fn:
        print(json.dumps({'error': 'unsupported tool: %s' % tool},
                         ensure_ascii=False))
        return 1
    try:
        print(json.dumps(fn(args), ensure_ascii=False))
        return 0
    except Exception as e:
        print(json.dumps({'error': str(e)}, ensure_ascii=False))
        return 1


if __name__ == '__main__':
    sys.exit(main())
