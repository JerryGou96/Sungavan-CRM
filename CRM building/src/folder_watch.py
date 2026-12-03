#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""本地文件夹投递 → CRM 自动同步。

企微那条 IM 通道读不到消息（公司没开会话存档），所以改成盯本机文件夹：
你把《客户订单情况》Excel 丢进去 → 我自动同步 → 回执发到你企业微信私聊
（发送通道是通的，已验证）。

默认盯两处：
  1) ~/Downloads          只要文件名带「客户订单情况」就会被收（符合你现在的使用习惯）
  2) ~/Desktop/CRM投递    专用投递箱，放什么都收（表格按类型处理，截图只归档）

用法：
  python3 folder_watch.py                # 干跑，只看会不会收、会怎么分类
  python3 folder_watch.py --apply        # 真正写库（定时任务用这个）
  python3 folder_watch.py --since-hours 48
  python3 folder_watch.py --no-notify    # 不发企微回执
"""
import argparse
import hashlib
import os
import shutil
import sys
from datetime import datetime, timedelta

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
import wecom_sync as WS                      # 复用分类 / daily_sync / osd / 回执逻辑

HOME = os.path.expanduser('~')
DROPBOX = os.path.join(HOME, 'Desktop', 'CRM投递')
DOWNLOADS = os.path.join(HOME, 'Downloads')
ARCHIVE = os.path.join(BASE, 'watched_archive')     # 处理完挪到这里，避免重复跑
OSD_INBOX = os.path.join(BASE, 'osd_inbox')         # 回款截图归档
STATE_FILE = os.path.join(BASE, 'watch_state.json')
LOG_FILE = os.path.join(BASE, 'watch.log')

ORDER_KEY = ('客户订单情况', '订单情况', '客户订单')
OSD_KEY = ('待回款', '回款', '欠款', 'outstanding')
ALL_KEY = ORDER_KEY + OSD_KEY

# 微信 clawbot（OpenClaw）收到文件的落点。注意：这里的文件名会被改成 UUID，
# 所以不能靠文件名判断，必须看内容。
CLAWDBOT_INBOX = os.path.join(HOME, '.clawdbot', 'media', 'inbound')


class JsonState(dict):
    """极简 state：dict 落盘。"""
    def __init__(self, path):
        super().__init__()
        self.path = path
        if os.path.exists(path):
            try:
                with open(path, encoding='utf-8') as fh:
                    self.update(__import__('json').load(fh))
            except Exception:
                pass

    def save(self):
        import json
        with open(self.path, 'w', encoding='utf-8') as fh:
            json.dump(dict(self), fh, ensure_ascii=False, indent=1)


def log(msg):
    line = '[%s] %s' % (datetime.now().strftime('%Y-%m-%d %H:%M:%S'), msg)
    print(line)
    try:
        with open(LOG_FILE, 'a', encoding='utf-8') as fh:
            fh.write(line + '\n')
    except Exception:
        pass


def file_hash(path):
    h = hashlib.md5()
    try:
        with open(path, 'rb') as fh:
            for chunk in iter(lambda: fh.read(1 << 20), b''):
                h.update(chunk)
    except Exception:
        return None
    return h.hexdigest()


def scan_dir(d):
    """返回 [(path, name, mtime)]，找不到目录就空。"""
    if not os.path.isdir(d):
        return []
    out = []
    for name in os.listdir(d):
        p = os.path.join(d, name)
        if not os.path.isfile(p) or name.startswith('~$') or name.startswith('.'):
            continue
        if not name.lower().endswith(WS.TABLE_EXT + WS.IMAGE_EXT):
            continue
        try:
            m = datetime.fromtimestamp(os.path.getmtime(p))
        except Exception:
            continue
        out.append((p, name, m))
    return out


def probe_content(path):
    """按文件内容判断类型（clawbot  inbound 里文件名是 UUID，只能看内容）。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in WS.IMAGE_EXT:
        return 'screenshot'
    if ext not in WS.TABLE_EXT:
        return 'unknown'
    if ext == '.csv':
        try:
            with open(path, encoding='utf-8-sig', errors='ignore') as fh:
                head = fh.readline().lower()
            if '客户订单情况' in head or '订单' in head:
                return 'orders'
        except Exception:
            pass
        return 'unknown'
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
    except Exception:
        return 'unknown'
    if '美仓订单外库存' in names:
        return 'orders'
    joined = ' '.join(names).lower()
    if any(k.lower() in joined for k in OSD_KEY):
        return 'outstanding'
    if '订单' in joined or 'order' in joined:
        return 'orders'
    return 'unknown'


def decide_kind(path, name, source):
    """收还是不收、当什么处理。

    clawbot 收件箱 / CRM投递箱：看内容（文件名没意义）
    下载目录：文件名必须像订单表，内容也要对得上 —— 双重保险，避免误吞私人 Excel
    """
    if source == '下载目录':
        if not any(k in name for k in ALL_KEY):
            return 'unknown'
        return probe_content(path)
    return probe_content(path)


def latest_orders_excel(days=90):
    """最近一份能识别的订单 Excel（crm_cli offers 不带参数时用）。"""
    cands = [c for c in pick_candidates(24 * days)
             if decide_kind(c[0], c[1], c[3]) == 'orders']
    if not cands:
        return None
    return max(cands, key=lambda x: x[2])[0]


def pick_candidates(since_hours):
    """从 Downloads + 投递箱挑候选文件。

    Downloads 只收「名字像订单/回款」的，避免误吞私人 Excel；
    投递箱只要你放进来的表格和截图都收。
    """
    cutoff = datetime.now() - timedelta(hours=since_hours)
    cands = []
    for path, name, m in scan_dir(DOWNLOADS):
        if m < cutoff:
            continue
        if any(k in name for k in ALL_KEY):
            cands.append((path, name, m, '下载目录'))
    for path, name, m in scan_dir(DROPBOX):
        cands.append((path, name, m, 'CRM投递箱'))
    # 微信 clawbot 的收件箱：文件名是 UUID，全靠内容识别
    for path, name, m in scan_dir(CLAWDBOT_INBOX):
        cands.append((path, name, m, '微信clawbot'))
    cands.sort(key=lambda x: x[2])
    return cands


def archive_file(path, name, ok):
    """处理完挪到归档目录，防止下次重复处理。"""
    sub = 'ok' if ok else 'failed'
    dst_dir = os.path.join(ARCHIVE, datetime.now().strftime('%Y%m'), sub)
    os.makedirs(dst_dir, exist_ok=True)
    stamp = datetime.now().strftime('%m%d_%H%M')
    dst = os.path.join(dst_dir, '%s_%s' % (stamp, name))
    try:
        shutil.move(path, dst)
        return dst
    except Exception as e:
        log('  归档失败（留在原地）：%s' % e)
        return None


def handle_image(path, name):
    os.makedirs(OSD_INBOX, exist_ok=True)
    dst = os.path.join(OSD_INBOX, '%s_%s' % (
        datetime.now().strftime('%Y%m%d_%H%M%S'), name))
    try:
        shutil.copy2(path, dst)
    except Exception as e:
        return {'ok': False, 'applied': False, 'label': '截图归档失败',
                'detail': str(e)}
    return {'ok': True, 'applied': False, 'kind': 'screenshot',
            'label': '截图归档',
            'detail': '回款截图已存到 osd_inbox/%s，待你确认数字后再更新待回款表'
                      % os.path.basename(dst)}


def run(since_hours, apply_mode, notify, keep_in_place, target=''):
    st = JsonState(STATE_FILE)
    seen = st.setdefault('seen', {})
    if target:
        nm = os.path.basename(target)
        mt = datetime.fromtimestamp(os.path.getmtime(target))
        cands = [(target, nm, mt, '手工指定')]
    else:
        cands = pick_candidates(since_hours)
    if not cands:
        log('没有新文件（近 %dh）。' % since_hours)
        return []
    results = []
    for path, name, m, where in cands:
        h = file_hash(path)
        key = h or ('%s|%s' % (name, int(m.timestamp())))
        prev = seen.get(key) or {}
        # 只有「已写库 / 明确跳过 / 已归档」才不再处理；
        # 干跑成功(dry_ok)不算，允许反复试跑，直到真正 --apply 才占位
        if prev.get('archived') or prev.get('status') in ('applied', 'skip'):
            continue
        log('发现：%s（%s，改于 %s）' % (name, where, m.strftime('%m-%d %H:%M')))
        if path.lower().endswith(WS.IMAGE_EXT):
            r = handle_image(path, name)
            r.update({'name': name, 'group': where})
            results.append(r)
            seen[key] = {'file': name, 'at': WS.now_str(),
                         'status': 'applied' if r['ok'] else 'failed'}
            st.save()
            if not keep_in_place:
                archive_file(path, name, r['ok'])
                seen[key]['archived'] = True
                st.save()
            continue
        # 表格：先看内容判定类型，识别不出来就跳过（不挪走、不打扰）
        kind = decide_kind(path, name, where)
        if kind in ('unknown', 'screenshot'):
            # 截图已在上面按扩展名处理；这里认不出的表格静默跳过
            if kind == 'unknown':
                log('  跳过：内容里没有「美仓订单外库存」等标志，不像订单表')
            seen[key] = {'file': name, 'at': WS.now_str(), 'status': 'skip'}
            st.save()
            continue
        r = WS.process_file(path, name, apply_mode)
        r['group'] = where
        results.append(r)
        outcome = ('applied' if r.get('applied') else
                   'dry_ok' if r.get('ok') else 'failed')
        seen[key] = {'file': name, 'at': WS.now_str(),
                     'status': outcome, 'kind': r.get('kind')}
        st.save()
        # 把脚本细节也打到标准输出，方便 clawbot / 定时任务直接转发给人看
        for ln in (r.get('detail') or '').strip().splitlines()[-10:]:
            log('    %s' % ln[:130])
        if not keep_in_place:
            dst = archive_file(path, name, r.get('ok'))
            if dst:
                seen[key]['archived'] = True
                seen[key]['stored'] = os.path.basename(dst)
                st.save()
    st['last_run'] = WS.now_str()
    st.save()

    if notify and results and WS.SELF_UID:
        lines = ['**CRM 自动同步回执**',
                 '> %s · %s' % (WS.now_str(), '已写库' if apply_mode else '仅试跑'),
                 '']
        for r in results:
            flag = '✅' if r.get('ok') else '❌'
            lines.append('%s **%s** · %s' % (flag, r['name'], r.get('label', '')))
            detail = (r.get('detail') or '').strip()
            if detail:
                for ln in detail.splitlines()[-8:]:
                    lines.append('　`%s`' % ln[:100])
            if not r.get('applied'):
                lines.append('　_（未写库）_')
        WS.send_receipt(WS.SELF_UID, lines)
        log('回执已发到企业微信私聊')
    return results


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--since-hours', type=int, default=72,
                    help='只看最近多少小时内改动过的文件，默认 72')
    ap.add_argument('--apply', action='store_true', help='真正写库')
    ap.add_argument('--no-notify', action='store_true', help='不发企业微信回执')
    ap.add_argument('--keep', action='store_true',
                    help='处理完不挪到归档目录（默认会挪走，防止重复）')
    ap.add_argument('--list-only', action='store_true',
                    help='只列出会收哪些文件，不处理不挪走')
    ap.add_argument('--target', default='',
                    help='只处理这一个文件（含路径），用于手工触发')
    a = ap.parse_args()

    if a.list_only:
        cands = pick_candidates(a.since_hours)
        if not cands:
            print('近 %dh 没有符合条件的文件。' % a.since_hours)
            return
        print('近 %dh 会收到 %d 个文件：' % (a.since_hours, len(cands)))
        for path, name, m, where in cands:
            print('  %s  %-14s %-42s %s' % (
                m.strftime('%m-%d %H:%M'), '[' + where + ']', name[:42],
                decide_kind(path, name, where)))
        print('\n（unknown = 不会处理，会原样留在那儿）')
        return

    results = run(a.since_hours, a.apply, not a.no_notify, a.keep, a.target)
    if not results:
        print('本次没有要处理的文件。')
        return
    print('\n共 %d 个：' % len(results))
    for r in results:
        print('  %s %-36s %s%s' % ('✅' if r.get('ok') else '❌',
                                 r['name'][:36], r.get('label', ''),
                                 '' if r.get('applied') else '（未写库）'))


if __name__ == '__main__':
    sys.exit(main())
