#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""企业微信投递 → CRM 自动同步管道。

你在企微群里把 Excel 发给机器人，本脚本负责：
  拉取群消息 → 挑出表格文件 → 去重 → 下载 → 分类 → 调 daily_sync / osd_import → 群内回执

用法：
  python3 wecom_sync.py                          # 扫私聊 + 群，最近 24h，干跑
  python3 wecom_sync.py --apply                  # 实际写库（定时任务调用这个）
  python3 wecom_sync.py --since-hours 48
  python3 wecom_sync.py --images                 # 连回款截图一起收（只归档不改金额）
  python3 wecom_sync.py --no-dm                  # 只扫群，不看私聊
  python3 wecom_sync.py --local-file X.xlsx --kind orders   # 跳过企微，本地直跑

默认扫描两处收件箱：
  1) 你与机器人的**私聊**（不用建群、不用拉任何同事）
  2) 机器人所在的群里有消息的所有会话
"""
import argparse
import json
import os
import subprocess
import sys
from datetime import datetime, timedelta
import config

BASE = os.path.dirname(os.path.abspath(__file__))
INBOX = os.path.join(BASE, 'wecom_inbox')
STATE = os.path.join(BASE, 'wecom_state.json')
DAILY = os.path.join(BASE, 'daily_sync.py')
OSD = os.path.join(BASE, 'osd_import.py')

TABLE_EXT = ('.xlsx', '.xls', '.csv')
IMAGE_EXT = ('.png', '.jpg', '.jpeg', '.webp', '.gif', '.bmp')
ORDER_HINT = ('订单情况', '客户订单', 'order')
OSD_HINT = ('待回款', '回款', 'outstanding', '欠款')
MAX_LOOKBACK_DAYS = 7          # 官方限制：只能拉最近 7 天

# 授权真人用户（你自己）的会话 ID，用于「私聊发文件给机器人」这条路的收件箱。
# 可用环境变量 WECOM_SELF_UID 覆盖。
SELF_UID = config.WECOM_SELF_UID


def now_str():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def cli(args, expect_json=True, timeout=180):
    """调 wecom-cli，自动剥掉安全声明包装。"""
    proc = subprocess.run(['wecom-cli'] + args, capture_output=True,
                          text=True, timeout=timeout)
    raw = proc.stdout or ''
    if not expect_json:
        return proc.returncode, raw, proc.stderr
    try:
        data = json.loads(raw)
    except Exception:
        return None
    if isinstance(data, dict):
        for k in ('security_notice', 'extra_identity_context'):
            data.pop(k, None)
        if data.get('error'):
            print('  CLI error: %s' % data['error'])
            return None
    return data


def load_state():
    if os.path.exists(STATE):
        try:
            with open(STATE, encoding='utf-8') as fh:
                return json.load(fh)
        except Exception:
            pass
    return {'seen': {}, 'last_run': ''}


def save_state(st):
    with open(STATE, 'w', encoding='utf-8') as fh:
        json.dump(st, fh, ensure_ascii=False, indent=1)


def list_groups(begin, end):
    data = cli(['chat', 'groups', 'list', '--json',
                json.dumps({'begin_time': begin, 'end_time': end})]) or {}
    return data.get('chats') or []


def list_messages(chat_id, begin, end):
    """自动翻页拉全量消息。"""
    out, cursor, guard = [], None, 0
    while guard < 50:
        body = {'chat_id': chat_id, 'begin_time': begin, 'end_time': end}
        if cursor:
            body['cursor'] = cursor
        data = cli(['chat', 'messages', 'list', '--json', json.dumps(body)])
        if not data:
            break
        out.extend(data.get('messages') or [])
        if not data.get('has_more') or not data.get('next_cursor'):
            break
        cursor = data['next_cursor']
        guard += 1
    return out


def download(media_id, outdir):
    os.makedirs(outdir, exist_ok=True)
    data = cli(['message', 'files', 'get', '--media-id', media_id,
                '--output-dir', outdir], timeout=240)
    path = (data or {}).get('file_path')
    if path and os.path.exists(path):
        return path
    # 兜底：取目录里最新的文件（不限扩展名，便于截图）
    cands = [os.path.join(outdir, f) for f in os.listdir(outdir)]
    cands = [c for c in cands if os.path.isfile(c)]
    if not cands:
        return None
    return max(cands, key=os.path.getmtime)


def classify(path, name):
    blob = (name or '') + ' ' + os.path.basename(path or '')
    low = blob.lower()
    if any(h in blob or h in low for h in OSD_HINT) and '订单情况' not in blob:
        return 'outstanding'
    if any(h in blob or h in low for h in ORDER_HINT):
        return 'orders'
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
        if '美仓订单外库存' in names:
            return 'orders'
    except Exception:
        pass
    return 'unknown'


def extract_dry_summary(out, max_lines=12):
    """从 daily_sync 的 dry-run 输出里摘出人真正想看的那几行。"""
    keep, grab = [], False
    for raw in out.splitlines():
        line = raw.rstrip()
        s = line.strip()
        if '解析结果' in s:
            keep.append(s)
            grab = True
            continue
        if not grab:
            continue
        if s.startswith('---') or s.startswith('==='):
            continue
        if s.startswith('✅') or s.startswith('⚠') or s.startswith('❌'):
            keep.append(s)
            break
        if s:
            keep.append(s)
        if len(keep) >= max_lines:
            break
    return '\n'.join(keep).strip() or 'dry-run 通过，脚本无摘要输出'


def run_daily(path, apply_mode):
    """先 dry-run 探雷，无致命错误再 apply。"""
    pre = subprocess.run([sys.executable, DAILY, path, '--recent', '40'],
                         input='y\n', capture_output=True, text=True, timeout=900)
    tail = (pre.stdout or '') + (pre.stderr or '')
    fatal = pre.returncode != 0 or 'Traceback' in tail
    if fatal:
        return {'ok': False, 'detail': 'daily_sync dry-run 失败：%s' %
                (tail.strip().splitlines()[-1][:200] if tail.strip() else 'no output')}
    if not apply_mode:
        return {'ok': True, 'applied': False, 'detail': extract_dry_summary(tail)}
    proc = subprocess.run([sys.executable, DAILY, path, '--apply', '--recent', '40'],
                          input='y\n', capture_output=True, text=True, timeout=900)
    out = (proc.stdout or '') + (proc.stderr or '')
    ok = proc.returncode == 0 and 'Traceback' not in out
    summary = '\n'.join([l for l in out.splitlines() if l.strip()][-14:])
    return {'ok': ok, 'applied': True, 'detail': summary or '(无输出)'}


def run_osd(path, apply_mode):
    if not apply_mode:
        proc = subprocess.run([sys.executable, OSD, path],
                              capture_output=True, text=True, timeout=600)
        return {'ok': proc.returncode == 0, 'applied': False,
                'detail': (proc.stdout or proc.stderr or '')[-800:]}
    proc = subprocess.run([sys.executable, OSD, path, '--apply'],
                          capture_output=True, text=True, timeout=900)
    out = (proc.stdout or '') + (proc.stderr or '')
    return {'ok': proc.returncode == 0 and 'Traceback' not in out,
            'applied': True, 'detail': '\n'.join(
                [l for l in out.splitlines() if l.strip()][-10:])}


def handle(path, kind, apply_mode):
    if kind == 'orders':
        return '订单同步', run_daily(path, apply_mode)
    if kind == 'outstanding':
        return '待回款更新', run_osd(path, apply_mode)
    if kind == 'screenshot':
        # 回款截图：只归档，不自动改写金额（OCR 未校验，怕算错客户的钱）
        return '截图归档', {'ok': True, 'applied': False,
                            'detail': '已存到 %s，待你核对后再更新待回款表'
                                      % os.path.basename(path)}
    return '未识别', {'ok': False, 'applied': False,
                      'detail': '文件名与表结构都没识别出类型，'
                                '请命名为「客户订单情况」或「待回款」再发'}


def send_receipt(chat_id, lines):
    content = '\n'.join(lines)
    if len(content.encode('utf-8')) > 18000:
        content = content.encode('utf-8')[:18000].decode('utf-8', 'ignore')
    cli(['message', 'aibot', 'send', '--json', json.dumps({
        'chat_id': chat_id, 'msg_type': 'markdown',
        'markdown': {'content': content}})], timeout=120)


def process_file(path, name, apply_mode):
    kind = classify(path, name)
    label, res = handle(path, kind, apply_mode)
    return {'name': name, 'kind': kind, 'label': label, **res}


def build_targets(b, e, include_dm, only_group):
    """要扫描的会话：所有有消息的群 + 你与机器人的私聊。私聊不需要任何群/同事。"""
    targets = []
    for g in list_groups(b, e):
        name = g.get('chat_name') or '(未命名群)'
        if only_group and only_group not in name:
            continue
        targets.append({'id': g.get('chat_id'), 'name': name, 'type': 'group'})
    if include_dm and not only_group and SELF_UID:
        targets.append({'id': SELF_UID, 'name': '机器人私聊', 'type': 'single'})
    return targets


def pick_items(msgs, want_images):
    """挑出要下载的东西：表格文件，以及（可选的）图片。"""
    items = []
    for m in msgs:
        mt = m.get('msg_type')
        if mt == 'file':
            f = m.get('file') or {}
            fname = f.get('file_name') or ''
            if f.get('media_id') and fname.lower().endswith(TABLE_EXT):
                items.append((m, f['media_id'], fname, 'file'))
        elif mt == 'image' and want_images:
            img = m.get('image') or {}
            if img.get('media_id'):
                stamp = (m.get('send_time') or '').replace(' ', '_').replace(':', '')
                items.append((m, img['media_id'],
                              'screenshot_%s.png' % (stamp or 'img'), 'image'))
    return items


def scan(since_hours, apply_mode, only_group, do_receipt,
         include_dm=True, want_images=False):
    end = datetime.now()
    begin = end - timedelta(hours=min(since_hours, MAX_LOOKBACK_DAYS * 24))
    b, e = begin.strftime('%Y-%m-%d %H:%M:%S'), end.strftime('%Y-%m-%d %H:%M:%S')
    print('扫描窗口 %s ~ %s' % (b, e))
    st = load_state()
    targets = build_targets(b, e, include_dm, only_group)
    if not targets:
        print('没有会话：群里没消息，私聊也是空的。')
        print('请打开企业微信，直接给「勾健Jerry的机器人」发一条私聊消息'
              '（Excel 或回款截图），然后再跑一次。')
        st['last_run'] = now_str()
        save_state(st)
        return []
    print('会话 %d 个：%s' % (len(targets),
                          '、'.join('%s(%s)' % (t['name'], t['type']) for t in targets)))
    results = []
    for t in targets:
        msgs = list_messages(t['id'], b, e)
        if msgs:
            print('  「%s」%d 条消息' % (t['name'], len(msgs)))
        items = pick_items(msgs, want_images)
        if not items:
            continue
        outdir = os.path.join(INBOX, datetime.now().strftime('%Y%m%d'))
        for m, mid, fname, mtype in items:
            key = '%s|%s' % (t['id'], mid)
            if key in st['seen']:
                continue
            # 幂等标记先落盘，避免同一条被重复处理
            st['seen'][key] = {'file': fname, 'at': now_str(), 'status': 'pending'}
            save_state(st)
            print('  ↓ %s  %s  (%s)' % (t['name'], fname, m.get('send_time')))
            path = download(mid, outdir)
            if not path:
                st['seen'][key] = {'file': fname, 'at': now_str(),
                                   'status': 'download_failed'}
                results.append({'name': fname, 'ok': False, 'applied': False,
                                'kind': mtype, 'label': '下载失败',
                                'detail': '文件下载失败（可能已过期，超过 7 天的消息拉不到）',
                                'group': t['name'], 'chat': t['id']})
                save_state(st)
                continue
            if mtype == 'image':
                _, res = handle(path, 'screenshot', apply_mode)
                r = {'name': fname, 'kind': 'screenshot', 'label': '截图归档', **res}
            else:
                r = process_file(path, fname, apply_mode)
            r['group'] = t['name']
            r['chat'] = t['id']
            r['source'] = os.path.basename(path)
            results.append(r)
            st['seen'][key] = {'file': fname, 'at': now_str(),
                               'status': 'ok' if r.get('ok') else 'failed',
                               'kind': r.get('kind')}
            save_state(st)
    st['last_run'] = now_str()
    save_state(st)

    if do_receipt and results:
        for cid in {r.get('chat') for r in results if r.get('chat')}:
            items = [r for r in results if r.get('chat') == cid]
            who = items[0].get('group') or '会话'
            lines = ['**CRM 自动同步回执**',
                     '> %s · %s' % (now_str(), '已写库' if apply_mode else '仅试跑'),
                     '']
            for r in items:
                flag = '✅' if r.get('ok') else '❌'
                lines.append('%s **%s**' % (flag, r['name']))
                lines.append('　处理：%s%s' % (r.get('label', ''),
                                            '' if r.get('applied') else '（未写库）'))
                detail = (r.get('detail') or '').strip()
                if detail:
                    for ln in detail.splitlines()[-6:]:
                        lines.append('　`%s`' % ln[:90])
            send_receipt(cid, lines)
            print('回执已发到「%s」' % who)
    return results


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--since-hours', type=int, default=24)
    ap.add_argument('--apply', action='store_true')
    ap.add_argument('--only-group', default='')
    ap.add_argument('--no-receipt', action='store_true')
    ap.add_argument('--local-file', default='')
    ap.add_argument('--kind', default='', choices=['', 'orders', 'outstanding'])
    ap.add_argument('--no-dm', action='store_true',
                    help='不扫描与机器人的私聊，只扫群')
    ap.add_argument('--images', action='store_true',
                    help='连图片一起收（回款截图会归档但不自动改金额）')
    a = ap.parse_args()

    if a.local_file:
        kind = a.kind or classify(a.local_file, os.path.basename(a.local_file))
        r = process_file(a.local_file, os.path.basename(a.local_file), a.apply)
        print('%s → %s | ok=%s applied=%s' % (r['name'], r['label'], r['ok'], r['applied']))
        print(r.get('detail') or '')
        return

    results = scan(a.since_hours, a.apply, a.only_group, not a.no_receipt,
                   include_dm=not a.no_dm, want_images=a.images)
    if not results:
        print('本次没有新文件。')
        return
    print('\n处理 %d 个文件' % len(results))
    for r in results:
        print('  %s %-40s ok=%s applied=%s' %
              ('✅' if r.get('ok') else '❌', r['name'][:40], r.get('ok'), r.get('applied')))


if __name__ == '__main__':
    sys.exit(main())
