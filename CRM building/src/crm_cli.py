#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CRM 统一命令入口 —— 给微信 clawbot（OpenClaw）远程调用。

clawbot 收到文件后只需要跑一条命令，拿到纯文本输出原样转发即可。

用法：
  python3 crm_cli.py file <路径>      # 智能模式：看内容决定做什么（clawbot 用这个）
  python3 crm_cli.py sync <excel>    # 只同步订单（直接写库）
  python3 crm_cli.py offers [excel]  # 只出库存报价图，返回 PNG 路径
  python3 crm_cli.py osd [客户...]   # 出回款图：不带参数=全部客户，可跟多个客户名
  python3 crm_cli.py osd --list      # 列出待回款明细表里有哪些客户
  python3 crm_cli.py osd-sync <图>   # 回款图 OCR → 校验 → 写库（小勾用）
  python3 crm_cli.py price <客户> <型号关键词>   # 查历史最低价 / 价格时间线
  python3 crm_cli.py price <关键词>              # 单个参数不是客户名时 = 全部客户搜型号
  python3 crm_cli.py price --list                # 列出可查客户
  python3 crm_cli.py price-sync [excel]          # 全量重建「客户历史成交价」表
  python3 crm_cli.py quote <关键词>              # 查产品基准价 / 箱规 / SKU / EAN
  python3 crm_cli.py quote-sync                  # 从腾讯文档刷新「通用报价表」
  python3 crm_cli.py ask                        # 列页面助手的待答问题 / 待确认申请
  python3 crm_cli.py ask-reply <ID> "<答案>"     # 回答，答案会实时回流到页面
  python3 crm_cli.py ask-preview <ID>            # 生成腾讯文档写入预览（不写）
  python3 crm_cli.py ask-write <ID> --confirm    # ⚠️ 仅 Jerry 明确回复「写」后才可执行
  python3 crm_cli.py unf [客户] [关键词]          # 查未履约订单（单参数不是客户名时=关键词）
  python3 crm_cli.py unf --list                  # 列出可查客户
  python3 crm_cli.py unf-sync [excel]            # 全量重建「未履约订单」表

设计约定：
  - 输出全部是给人看的中文，最后一行如有图片一定是「PNG: <绝对路径>」
  - sync 直接写库（Jerry 2026-10-31 定：不要干跑安全锁），但只认「美仓订单外库存」
    结构的订单表，认不出的文件一律不碰
  - osd 只出「待回款明细」表里已有数据的客户；图里没出现的客户出不了，
    要先让 Jerry 发该客户的回款图走 osd-sync 写库
  - price 读「客户历史成交价」表（Jerry 2026-11-14 定）；每次订单 Excel 同步成功后
    自动刷新该表，失败只提示、不影响主流程
  - quote 读「通用报价表」sZIhhk2Ygvup8aizFSxqG6（2026-11-17 补全字段）；权威源是
    腾讯文档《Drones报价表总表》，E 列最低售价按规则绝不写入
  - ask* 处理 CRM 页面「小勾助手」浮窗的问答信箱与新增产品申请；
    ⚠️ ask-write 必须带 --confirm，且只有 Jerry 针对这一条明确回复「写」才可执行
"""
import os
import subprocess
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
import folder_watch as FW          # 复用内容识别 / 截图归档
import wecom_sync as WS            # 复用 daily_sync 调用逻辑


def sh(args, timeout=600):
    return subprocess.run([sys.executable] + args,
                          capture_output=True, text=True, timeout=timeout)


def print_detail(detail, limit=10):
    """只留人看得懂的行，过滤分隔线、进度提示、内部日志。"""
    lines = []
    for ln in (detail or '').strip().splitlines():
        s = ln.strip()
        if (not s or s.startswith('---') or s.startswith('===')
                or '写入中' in s or s.startswith('同步日志')):
            continue
        lines.append(s)
    for ln in lines[-limit:]:
        print('   %s' % ln[:130])
    return lines


def refresh_price(excel_path):
    """订单 Excel 同步成功后，顺带全量重建历史成交价表。失败不影响主流程。

    返回 (ok, msg)，供 print_sync_receipt 汇总「本次到底更了哪些表」。
    """
    try:
        import price_lib as PL
        ok, msg = PL.sync(excel_path)
        print('   %s 历史成交价表：%s' % ('✅' if ok else '⚠️', msg))
        return (bool(ok), msg)
    except Exception as e:
        msg = str(e)[:150]
        print('   ⚠️ 历史成交价表未刷新（不影响订单同步）：%s' % msg)
        return (False, msg)


def refresh_unfulfilled(excel_path):
    """订单 Excel 同步成功后，顺带全量重建未履约订单表。失败不影响主流程。"""
    try:
        import unfulfilled_lib as UF
        ok, msg = UF.sync(excel_path)
        print('   %s 未履约订单表：%s' % ('✅' if ok else '⚠️', msg))
        return (bool(ok), msg)
    except Exception as e:
        msg = str(e)[:150]
        print('   ⚠️ 未履约订单表未刷新（不影响订单同步）：%s' % msg)
        return (False, msg)


def print_sync_receipt(name, receipt, ok_offers):
    """订单 Excel 同步后，给 Jerry 一份「本次到底更新了哪些 CRM 表」的回执。

    小勾会把输出原样转述到微信，所以这段要短、用 ✅/⚠️ 一眼可判成败。
    ok_offers: True 已出图 / False 出图失败 / None 未执行（sync 命令不含出图）。
    """
    main_ok = bool(receipt.get('main'))

    def item(v, good):
        if v is None:
            return '⏭️ 未执行'
        return ('✅ ' + good) if v[0] else ('⚠️ 失败：' + str(v[1])[:70])

    def offer(v):
        if v is None:
            return '⏭️ 未执行'
        return '✅ 已更新' if v else '⚠️ 失败（见上方日志）'

    L = ['', '══════ CRM 同步回执 ══════', '来源：%s' % name]
    if not main_ok:
        L.append('⛔ 主同步未写库，联动更新全部跳过（请看上方日志）')
    else:
        L.append('① 订单 / 库存 / 客户 / 回款状态 / 客户售价 / 同步日志   ✅ 已写库')
        L.append('② 客户历史成交价表          ' + item(receipt.get('price'), '已全量重建'))
        L.append('③ 未履约订单表              ' + item(receipt.get('unf'), '已全量重建'))
        L.append('④ 报价图快照 + 通用报价表(价/箱规) + 库存报价图   ' + offer(ok_offers))
        bad = []
        for k, v in (('历史成交价表', receipt.get('price')),
                     ('未履约订单表', receipt.get('unf'))):
            if v and not v[0]:
                bad.append(k)
        if ok_offers is False:
            bad.append('报价图')
        if bad:
            L.append('⚠️ 有 %d 项未更新：%s（其它表已正常同步，可单独重跑）'
                     % (len(bad), ' / '.join(bad)))
        else:
            L.append('✅ 本次 CRM 全套信息已同步更新')
    L.append('注：待回款明细 / 基准报价主数据不从订单表更新（各有独立数据源）')
    L.append('══════════════════════════')
    print('\n'.join(L))


def do_unf(rest):
    """未履约订单查询：输出纯中文，方便微信里原样转发。"""
    import unfulfilled_lib as UF
    if rest and rest[0] in ('--list', '-l'):
        print('可查客户：' + ' / '.join(UF.customers()))
        return True
    cust, kw = (rest[0] if rest else None), (rest[1] if len(rest) > 1 else '')
    cs = UF.customers()
    resolved, cands, amb = UF.resolve_customer(cust, cs) if cust else (None, cs, False)
    if amb:
        print('客户名有歧义，可能是：' + ' / '.join(cands))
        return False
    if resolved:
        cust = resolved
    elif not kw:
        kw, cust = cust, None          # 单参数不是客户名 → 当作关键词
    elif cust:
        print('没找到客户「%s」。现有客户：%s' % (cust, ' / '.join(cs)))
        return False
    st, rows = UF.search(cust, kw)
    print(UF.format_report(cust, kw, st, rows))
    return True


def do_unf_sync(rest):
    """全量重建未履约订单表（不传路径则自动取最新正式《客户订单情况》Excel）。"""
    import unfulfilled_lib as UF
    ok, msg = UF.sync(rest[0] if rest else None)
    print(('✅ ' if ok else '❌ ') + msg)
    return ok


def do_price(rest):
    """客户历史成交价查询：输出纯中文，方便微信里原样转发。"""
    import price_lib as PL
    if not rest:
        print('用法：price <客户> <型号关键词>　或　price <型号关键词>　或　price --list')
        return False
    if rest[0] in ('--list', '-l'):
        print('可查客户：' + ' / '.join(PL.customers()))
        return True

    cust, kw = rest[0], (rest[1] if len(rest) > 1 else '')
    cs = PL.customers()
    resolved, cands, amb = PL.resolve_customer(cust, cs)
    if amb:
        print('客户名有歧义，可能是：' + ' / '.join(cands))
        return False
    if resolved:
        cust = resolved
    elif not kw:
        kw, cust = cust, None          # 单参数不是客户名 → 当作型号关键词，查全部客户
    else:
        print('没找到客户「%s」。现有客户：%s' % (cust, ' / '.join(cs)))
        return False

    st, rows = PL.search(cust, kw)
    print(PL.format_report(cust, kw, st, rows))
    return True


def do_price_sync(rest):
    """全量重建历史成交价表（不传路径则自动取最新正式《客户订单情况》Excel）。"""
    import price_lib as PL
    ok, msg = PL.sync(rest[0] if rest else None)
    print(('✅ ' if ok else '❌ ') + msg)
    return ok


def do_quote(rest):
    """产品基准报价 / 箱规查询；不传关键词则列出全部产品。"""
    import base_quote_lib as BQ
    kw = rest[0] if rest else ''
    print(BQ.format_search(kw))
    return True


def do_quote_sync(rest):
    """从腾讯文档《Drones报价表总表》刷新基准报价表（幂等）。"""
    import base_quote_lib as BQ
    ok, msg = BQ.sync()
    print(('✅ ' if ok else '❌ ') + msg)
    return ok


def do_ask(rest):
    """页面助手：列待答问题 / 待确认申请。"""
    import assistant_lib as AL
    print(AL.format_pending())
    return True


def do_ask_reply(rest):
    if len(rest) < 2:
        print('用法：ask-reply <ID前8位> "<答案>"')
        return False
    import assistant_lib as AL
    ok, msg = AL.reply(rest[0], ' '.join(rest[1:]))
    print(msg)
    return ok


def do_ask_preview(rest):
    if not rest:
        print('用法：ask-preview <ID前8位>')
        return False
    import assistant_lib as AL
    ok, msg = AL.preview(rest[0])
    print(msg)
    return ok


def do_ask_write(rest, args):
    """⚠️ 确认闸门：必须 --confirm，且由 Jerry 明确回复「写」后才调用。"""
    if not rest:
        print('用法：ask-write <ID前8位> --confirm')
        return False
    import assistant_lib as AL
    ok, msg = AL.write(rest[0], confirm='--confirm' in args)
    print(msg)
    return ok


def do_ask_reject(rest):
    if not rest:
        print('用法：ask-reject <ID前8位> [原因]')
        return False
    import assistant_lib as AL
    ok, msg = AL.reject(rest[0], ' '.join(rest[1:]))
    print(msg)
    return ok


def do_sync(path):
    name = os.path.basename(path)
    r = WS.process_file(path, name, True)          # apply=True，直接写库
    print('✅ %s' % name)
    print('   处理：%s%s' % (r.get('label', ''),
                             '' if r.get('applied') else '（未写库）'))
    print_detail(r.get('detail'))
    # 主表写库成功后，联动刷新派生表。收集每一步成败，供回执汇总。
    main_ok = bool(r.get('ok') and r.get('applied'))
    receipt = {'main': main_ok}
    if main_ok:
        receipt['price'] = refresh_price(path)
        receipt['unf'] = refresh_unfulfilled(path)
    r['receipt'] = receipt
    return r.get('ok'), r


def do_offers(path):
    proc = sh([os.path.join(BASE, 'build_quote_image_v2.py'), path], timeout=900)
    out = (proc.stdout or '') + (proc.stderr or '')
    png = ''
    for line in out.splitlines():
        if line.strip().startswith('PNG:'):
            png = line.split('PNG:', 1)[1].strip()
    if png and os.path.exists(png):
        print('✅ 库存报价图已生成：')
        print('PNG: %s' % png)
        return True
    print('❌ 报价图生成失败：')
    print_detail(out, limit=8)
    return False


def do_osd(customers):
    """customers: 客户名列表（空 = 全部客户）。"""
    args = [os.path.join(BASE, 'osd_image.py')] + list(customers)
    proc = sh(args, timeout=300)
    out = (proc.stdout or '').strip()
    if proc.returncode != 0:
        print('❌ 回款图生成失败：')
        print_detail((proc.stderr or '') + out, limit=8)
        return False
    pngs = [tok for ln in out.splitlines() for tok in ln.split()
            if tok.endswith('.png')]
    print(out)
    for p in pngs:
        print('PNG: %s' % p)
    return True


def do_osd_sync(path, apply_mode):
    """回款图：OCR → 校验 →（校验全绿时）写库。失败时输出预览+异常。"""
    args = [os.path.join(BASE, 'osd_ocr.py'), path]
    if apply_mode:
        args.append('--apply')
    proc = sh(args, timeout=300)
    out = ((proc.stdout or '') + (proc.stderr or '')).strip()
    print(out)
    return proc.returncode == 0


def cmd_file(path):
    """clawbot 主入口：看内容决定做什么。"""
    if not os.path.isfile(path):
        print('❌ 文件不存在：%s' % path)
        return 1
    name = os.path.basename(path)
    kind = FW.decide_kind(path, name, 'clawbot')
    print('识别：%s → %s' % (name, kind))
    print()

    if kind == 'orders':
        ok, r = do_sync(path)
        print()
        ok2 = do_offers(path)
        print_sync_receipt(name, r.get('receipt', {}), ok2)
        return 0 if (ok and ok2) else 1

    if kind == 'outstanding' or kind == 'screenshot':
        # 图片先试回款图解析（结构强约束：表格网格 + 数量×单价==金额 + 合计对账，
        # 认不出/校验不过就不会写库）；解析成功才自动写库，否则归档
        if path.lower().endswith(FW.WS.IMAGE_EXT):
            # 只 OCR 一次（单张约 80s，跑两遍容易撞小勾超时）：
            # 直接带 --apply 跑，靠输出判断走向 —— 校验不过 osd_ocr 会拒绝写库
            proc = sh([os.path.join(BASE, 'osd_ocr.py'), path, '--apply'],
                      timeout=300)
            out = ((proc.stdout or '') + (proc.stderr or '')).strip()
            if '写库完成' in out:
                print('识别：%s → 回款图（已写入待回款明细表）' % name)
                print()
                print(out)
                return 0
            if '⛔ 存在未解决的异常' in out:
                print('识别：%s → 回款图，但校验未通过，未写库' % name)
                print()
                print(out)
                return 1
            if kind == 'outstanding':
                r = FW.handle_image(path, name)
                print('✅ %s' % name if r.get('ok') else '⚠️ %s' % name)
                print('   处理：%s' % r.get('label', ''))
                print_detail(r.get('detail'))
                return 0 if r.get('ok') else 1
        elif kind == 'outstanding':
            r = {'ok': False, 'label': '未处理（待回款表格文件不自动导入）',
                 'detail': '识别为待回款表，但只有截图才走 OCR 自动导入。'
                           '已在对话里保留归档副本，要更新「待回款明细」表请找 Jerry 确认。'}
            print('⚠️ %s' % name)
            print('   处理：%s' % r.get('label', ''))
            print_detail(r.get('detail'))
            return 0 if r.get('ok') else 1
        r = FW.handle_image(path, name)      # 普通截图：归档
        print('✅ %s' % name)
        print('   处理：%s' % r.get('label', ''))
        print_detail(r.get('detail'))
        return 0 if r.get('ok') else 1

    print('⚠️ 认不出这是什么（既不是「美仓订单外库存」结构的订单表，'
          '也不是待回款表）。原样保留，没有动 CRM。')
    return 1


def main():
    args = sys.argv[1:]
    if not args:
        print(__doc__)
        return 1
    cmd, rest = args[0], args[1:]
    if cmd == 'file' and rest:
        return cmd_file(rest[0])
    if cmd == 'sync' and rest:
        ok, r = do_sync(rest[0])
        print_sync_receipt(os.path.basename(rest[0]), r.get('receipt', {}), None)
        return 0 if ok else 1
    if cmd == 'offers':
        path = rest[0] if rest else FW.latest_orders_excel()
        return 0 if do_offers(path) else 1
    if cmd == 'osd':
        return 0 if do_osd(rest) else 1
    if cmd == 'osd-sync' and rest:
        return 0 if do_osd_sync(rest[0], '--apply' in args or '-apply' in args) else 1
    if cmd == 'price':
        return 0 if do_price(rest) else 1
    if cmd == 'price-sync':
        return 0 if do_price_sync(rest) else 1
    if cmd == 'quote':
        return 0 if do_quote(rest) else 1
    if cmd == 'quote-sync':
        return 0 if do_quote_sync(rest) else 1
    if cmd == 'ask':
        return 0 if do_ask(rest) else 1
    if cmd == 'ask-reply':
        return 0 if do_ask_reply(rest) else 1
    if cmd == 'ask-preview':
        return 0 if do_ask_preview(rest) else 1
    if cmd == 'ask-write':
        return 0 if do_ask_write(rest, args) else 1
    if cmd == 'ask-reject':
        return 0 if do_ask_reject(rest) else 1
    if cmd == 'unf':
        return 0 if do_unf(rest) else 1
    if cmd == 'unf-sync':
        return 0 if do_unf_sync(rest) else 1
    print(__doc__)
    return 1


if __name__ == '__main__':
    sys.exit(main())
