# -*- coding: utf-8 -*-
"""「小勾问答」表处理逻辑 + 腾讯文档反向写入（带确认闸门）。

链路（2026-11-17 Jerry 拍板：混合方案 + 先预览再写）：
  CRM 页面浮窗 ──写问题──▶ 资料库「小勾问答」表 ──读待答──▶ 小勾
  小勾 ──ask-reply──▶ 写答案回表 ──db.onUpdated──▶ 页面实时显示

  新产品/报价：页面表单 ──▶ 表（类型=新增产品，状态=待确认）
  ──ask-preview──▶ 生成写入预览（目标行 + 7 列值）
  ──Jerry 明确回复「写」──▶ ask-write --confirm ──▶ 腾讯文档 set_range_value
  ──▶ 刷新 CRM 基准报价表 ──▶ 状态=已写入

⚠️ 确认闸门：ask-write 必须带 --confirm，且只有 Jerry 针对这一条明确说「写」才可执行。
   一次确认只对一条申请有效。小勾不得自行判断"应该可以写"。
⚠️ 腾讯文档 E 列「最低售价」按手册禁令留空，绝不写入。
⚠️ 资料库查询单页上限 200，读取必须翻页。
"""

from __future__ import annotations

import csv
import datetime
import io
import json
import os
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import dbx  # noqa: E402
import build_quote_image_v2 as BQ  # noqa: E402
import config

BASE = os.path.dirname(os.path.abspath(__file__))
DB_ID = 'b2G9Di3TqZTOpUwAcv2mU0'
TDOC_FILE_ID = config.TDOC_FILE_ID
TDOC_SHEET_ID = config.TDOC_SHEET_ID
TDOC_URL = config.TDOC_URL
HEADER_ROW = config.TDOC_HEADER_ROW
DATA_START = 5          # 数据从第 6 行开始
COLS = ['产品名', 'SKU', 'EAN', '基准价', '（最低售价留空）', '每箱数量', '产品类别']


def now_cst():
    return datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8)))


def _stamp():
    return now_cst().strftime('%Y-%m-%d %H:%M')


# ---------------- 资料库读写 ----------------

def _raw_rows():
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
    return [dict((r.get('properties') or r), record_id=r.get('record_id'))
            for r in _raw_rows()]


def _text(v):
    return {'text': str(v or '')}


def _update(rid, props):
    return dbx.update(DB_ID, [{'record_id': rid, 'properties': props}])


def pending():
    """待回答 + 待确认的条目，按提问时间升序。"""
    rs = [r for r in all_rows() if str(r.get('状态') or '') in ('待回答', '待确认')]
    return sorted(rs, key=lambda x: str(x.get('提问时间') or ''))


def format_pending():
    rs = pending()
    if not rs:
        return '目前没有待处理的问题或申请。'
    out = ['待处理 %d 条：' % len(rs), '']
    for r in rs:
        out.append('[%s] %s ｜ %s ｜ %s' % (
            str(r.get('record_id') or '')[:8],
            str(r.get('状态') or ''),
            str(r.get('类型') or ''),
            str(r.get('问题') or str(r.get('产品名') or ''))[:60]))
        if str(r.get('类型') or '') == '新增产品':
            out.append('    产品：%s ｜ 基准价 %s ｜ 每箱 %s ｜ SKU %s' % (
                r.get('产品名') or '—', r.get('基准价') or '—',
                r.get('每箱数量') or '—', r.get('SKU') or '—'))
    out += ['', '回答用：crm_cli.py ask-reply <ID前8位> "<答案>"',
            '预览用：crm_cli.py ask-preview <ID前8位>']
    return '\n'.join(out)


def reply(rid, answer):
    """把小勾的答案写回表；页面 db.onUpdated 会实时收到。"""
    row = _find(rid)
    if not row:
        return False, '没找到这条记录：%s' % rid
    if str(row.get('状态') or '') not in ('待回答', '待确认'):
        return False, '这条状态是「%s」，不是待回答，未改动' % row.get('状态')
    ok = _update(row['record_id'], {
        '答案': _text(answer),
        '状态': _text('已回答'),
        '处理时间': _text(_stamp()),
    })
    return bool(ok), ('✅ 已回复 [%s]，页面会自动刷新显示' % rid if ok
                      else '❌ 写回失败')


def _find(rid):
    """支持 record_id 前 8 位缩写。"""
    key = str(rid or '').strip()
    for r in all_rows():
        if str(r.get('record_id') or '') == key or str(r.get('record_id') or '').startswith(key):
            return r
    return None


def reject(rid, why=''):
    row = _find(rid)
    if not row:
        return False, '没找到这条记录'
    ok = _update(row['record_id'], {
        '状态': _text('已拒绝'),
        '答案': _text(why or 'Jerry 未批准写入'),
        '处理时间': _text(_stamp()),
    })
    return bool(ok), ('✅ 已标记拒绝' if ok else '❌ 更新失败')


# ---------------- 腾讯文档写入 ----------------

def _tdoc_call(tool, args, timeout=120):
    cli = BQ._tdoc_cli()
    p = subprocess.run(['python3', cli, 'tdoc_call', 'sheet-mcp', tool,
                        json.dumps(args, ensure_ascii=False)],
                       capture_output=True, text=True, timeout=timeout)
    raw = p.stdout.strip()
    if not raw:
        raise RuntimeError('腾讯文档无返回：%s' % p.stderr[:200])
    dec = json.JSONDecoder()
    idx, objs = 0, []
    while idx < len(raw):
        try:
            obj, end = dec.raw_decode(raw, idx)
            objs.append(obj)
            idx = end
        except ValueError:
            idx += 1
        if len(objs) >= 3:
            break
    if not objs:
        raise RuntimeError('腾讯文档返回无法解析：%s' % raw[:200])
    return objs[0], raw


def _tdoc_csv():
    obj, _ = _tdoc_call('get_cell_data', {
        'file_id': TDOC_FILE_ID, 'sheet_id': TDOC_SHEET_ID,
        'start_row': 0, 'end_row': 299, 'start_col': 0,
        'end_col': 6, 'return_csv': True,
    })
    inner = obj.get('result', {}).get('content', [{}])[0].get('text', '{}')
    try:
        data = json.loads(inner)
    except (ValueError, TypeError):
        raise RuntimeError('get_cell_data 返回结构异常')
    raw = data.get('csv_data') or ''
    if not raw.strip():
        raise RuntimeError('腾讯文档返回空 CSV')
    return raw


def next_row():
    """找数据区最后一个非空 A 列的下一行（0-based）。"""
    rows = list(csv.reader(io.StringIO(_tdoc_csv())))
    last = DATA_START - 1
    for i in range(DATA_START, len(rows)):
        if rows[i] and str(rows[i][0] or '').strip():
            last = i
    return last + 1, rows


def _values(row_index, rec):
    """构造 set_range_value 的 7 列值；E 列最低售价按禁令不写。"""
    price = float(rec.get('基准价') or 0)
    carton = int(float(rec.get('每箱数量') or 1))
    return [
        {'row': row_index, 'col': 0, 'value_type': 'STRING',
         'string_value': str(rec.get('产品名') or '')},
        {'row': row_index, 'col': 1, 'value_type': 'STRING',
         'string_value': str(rec.get('SKU') or '')},
        {'row': row_index, 'col': 2, 'value_type': 'STRING',
         'string_value': str(rec.get('EAN') or '')},
        {'row': row_index, 'col': 3, 'value_type': 'NUMBER', 'number_value': price},
        {'row': row_index, 'col': 5, 'value_type': 'NUMBER', 'number_value': carton},
        {'row': row_index, 'col': 6, 'value_type': 'STRING',
         'string_value': str(rec.get('产品类别') or '配件')},
    ]


def preview(rid):
    """生成写入预览，不写任何东西。返回 (ok, 文本)。"""
    rec = _find(rid)
    if not rec:
        return False, '没找到这条记录：%s' % rid
    if str(rec.get('类型') or '') != '新增产品':
        return False, '这条不是「新增产品」申请，请用 ask-reply 回答'
    name = str(rec.get('产品名') or '').strip()
    if not name:
        return False, '产品名为空，无法生成预览'
    try:
        r, rows = next_row()
    except Exception as e:
        return False, '读取腾讯文档失败：%s' % str(e)[:200]
    existing = [(i, x[0]) for i, x in enumerate(rows) if x and
                str(x[0] or '').strip().lower() == name.lower()]
    vals = _values(r, rec)
    out = ['📋 腾讯文档写入预览（尚未写入）', '']
    out.append('目标：%s ｜ 工作表 `<sheet_id>` ｜ 第 %d 行（0-based row=%d）'
               % (TDOC_URL, r + 1, r))
    out.append('当前数据区共 %d 条产品，新增后为第 %d 条'
               % (r - DATA_START, r - DATA_START + 1))
    out.append('')
    for col, label in enumerate(COLS):
        v = next((x for x in vals if x['col'] == col), None)
        if col == 4:
            out.append('  E  %-14s 留空（内部参考，按禁令不写）' % '最低售价')
        elif v:
            out.append('  %s  %-14s %s' % (chr(65 + col), label,
                                          v.get('string_value', v.get('number_value'))))
    if existing:
        out += ['', '⚠️ 腾讯文档里已有同名产品（第 %d 行：%s）——'
                '如果是改价而不是新增，请改用改价流程，别重复加行' % (existing[0][0] + 1, existing[0][1])]
    out += ['', '确认无误后，等 Jerry 针对这一条明确回复「写」，再执行：',
            '  crm_cli.py ask-write %s --confirm' % str(rec.get('record_id'))[:8],
            '', '写入前会自动备份整张表的 CSV 快照。']
    # 落一份预览，方便回溯
    snap = os.path.join(BASE, 'preview_tdoc_%s_%s.json' % (
        str(rec.get('record_id'))[:8], now_cst().strftime('%Y%m%d_%H%M%S')))
    json.dump({'record': rec, 'row': r, 'values': vals},
              open(snap, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    _update(rec['record_id'], {'状态': _text('待确认'),
                               '备注': _text('预览已生成：目标第 %d 行，待 Jerry 确认' % (r + 1))})
    return True, '\n'.join(out)


def write(rid, confirm=False):
    """执行写入。confirm 必须为 True（Jerry 明确回复「写」后小勾才传）。"""
    if not confirm:
        return False, ('❌ 未确认，拒绝写入。确认闸门：必须等 Jerry 针对这一条明确回复「写」，'
                       '再由小勾执行 ask-write <ID> --confirm')
    rec = _find(rid)
    if not rec:
        return False, '没找到这条记录：%s' % rid
    if str(rec.get('类型') or '') != '新增产品':
        return False, '这条不是新增产品申请'
    if str(rec.get('状态') or '') == '已写入':
        return False, '这条已经写入过了，别重复写'
    name = str(rec.get('产品名') or '').strip()
    try:
        r, rows = next_row()
        csv_raw = _tdoc_csv()
    except Exception as e:
        return False, '读取腾讯文档失败：%s' % str(e)[:200]

    backup = os.path.join(BASE, 'backup_tdoc_%s.csv' % now_cst().strftime('%Y%m%d_%H%M%S'))
    open(backup, 'w', encoding='utf-8').write(csv_raw)

    vals = _values(r, rec)
    try:
        obj, _ = _tdoc_call('set_range_value', {
            'file_id': TDOC_FILE_ID, 'sheet_id': TDOC_SHEET_ID, 'values': vals})
    except Exception as e:
        return False, '写入腾讯文档失败：%s（备份已留存 %s）' % (str(e)[:200], os.path.basename(backup))

    # 回读校验 A 列
    try:
        _, rows2 = next_row()
        written = str(rows2[r][0]).strip() if r < len(rows2) and rows2[r] else ''
    except Exception:
        written = ''
    if written.lower() != name.lower():
        return False, ('写入后回读第 %d 行 A 列为「%s」，预期「%s」；请人工核对腾讯文档，'
                      '备份 %s' % (r + 1, written, name, os.path.basename(backup)))

    # 刷新 CRM 基准报价表，让新产品立刻能在页面查到
    try:
        import base_quote_lib as BQL
        okq, msgq = BQL.sync()
    except Exception as e:
        okq, msgq = False, str(e)[:150]

    _update(rec['record_id'], {
        '状态': _text('已写入'),
        '答案': _text('已写入腾讯文档第 %d 行；基准报价表刷新：%s'
                    % (r + 1, '成功' if okq else '失败，需手动跑 quote-sync')),
        '处理时间': _text(_stamp()),
        '备注': _text('备份 %s' % os.path.basename(backup)),
    })
    return True, ('✅ 已写入腾讯文档第 %d 行：%s ｜ 备份 %s ｜ 基准报价表 %s'
                 % (r + 1, name, os.path.basename(backup), msgq if okq else '刷新失败：' + msgq))


def main():
    cmd = sys.argv[1] if len(sys.argv) > 1 else ''
    if cmd in ('pending', ''):
        print(format_pending())
    elif cmd == 'reply':
        ok, msg = reply(sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else '')
        print(msg)
        sys.exit(0 if ok else 1)
    elif cmd == 'preview':
        ok, msg = preview(sys.argv[2])
        print(msg)
        sys.exit(0 if ok else 1)
    elif cmd == 'write':
        ok, msg = write(sys.argv[2], confirm='--confirm' in sys.argv)
        print(msg)
        sys.exit(0 if ok else 1)
    elif cmd == 'reject':
        ok, msg = reject(sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else '')
        print(msg)
        sys.exit(0 if ok else 1)
    else:
        print(__doc__)


if __name__ == '__main__':
    main()
