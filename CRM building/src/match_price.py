# -*- coding: utf-8 -*-
"""把腾讯文档《Drones报价表总表》的官方报价，匹配到 CRM 历史成交型号上。"""
import csv, re, json, os, unicodedata
import config

Q = os.path.join(config.DATA_DIR, 'quote_sheet.csv')
P = os.path.join(config.DATA_DIR, 'prices.csv')


def num(v):
    if v is None:
        return None
    s = str(v).replace(',', '').replace('$', '').strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def load_quote():
    lines = open(Q, encoding='utf-8').read().split('\n')
    rows = []
    for i, l in enumerate(lines):
        if i < 5:
            continue
        cells = next(csv.reader([l]))
        if not cells or not cells[0].strip():
            continue
        rows.append({
            '产品名': cells[0].strip(),
            'SKU': cells[1].strip(),
            'EAN': cells[2].strip(),
            '价格': num(cells[3]),
            '最低售价': num(cells[4]),
            '每箱数量': num(cells[5]) if len(cells) > 5 else None,
            '类别': cells[6].strip() if len(cells) > 6 else '',
        })
    return rows


def norm(s):
    s = unicodedata.normalize('NFKC', str(s or '')).lower()
    s = re.sub(r'[（(][^）)]*(发货|客户|碥码)[^）)]*[）)]', '', s)
    s = re.sub(r'[（(][^）)]*$', '', s)
    s = re.sub(r'[*xX×]\s*\d+.*$', '', s)
    s = re.sub(r'\d+\s*(pcs|箱|台).*$', '', s)
    s = s.replace('demo', '')
    s = re.sub(r'[^a-z0-9\u4e00-\u9fff]+', ' ', s)
    return ' '.join(s.split())


def compact(s):
    return re.sub(r'[^a-z0-9\u4e00-\u9fff]', '', norm(s))


# 人工兜底别名（compact 后的成交叫法 -> 报价表产品名子串；None = 需人工定价）
ALIAS = {
    'm400': 'Matrice 400', 'm4e': 'Matrice 4E', 'm4t': 'Matrice 4T',
    'm4td': 'Matrice 4TD', 'm4d': 'Matrice 4D', 'matrice4d': 'Matrice 4D', 'm3m': 'Matrice 3M',
    'l3': 'Zenmuse L3', 'h30t': 'Zenmuse H30T',
    'al1': 'Zenmuse AL1', 'al1spotlight': 'Zenmuse AL1', 'djial1spotlight': 'Zenmuse AL1',
    'as1': 'AS1 Speaker', 'bs100': 'BS100', 'tb100': 'TB100', 'tb30': 'TB30',
    'wb37': 'WB37', 'p1': 'Zenmuse P1', 's1': 'Zenmuse S1', 'v1': 'Zenmuse V1',
    'rcplus2': 'RC Plus 2 Controller', 'jdircplus2': 'RC Plus 2 Controller',
    'jdirclpus2': 'RC Plus 2 Controller', 'jdircrplus2': 'RC Plus 2 Controller',
    'rcplus2strapandbracketkit': 'RC Plus 2 Strap',
    '4系列电池': 'Matrice 4 Series Battery', '4系列电池24': 'Matrice 4 Series Battery',
    'drtk3': None,                       # 多功能基站 / FDRTK 二义
    'fdrtk': 'FDRTK',
    'drtk3multifunctionalstation': 'Multifunctional Station',
    'drtk3multifunctionmobilestation': 'Multifunctional Station',
    'drtk3relayfixeddeploymentversion': 'Relay Fixed Deployment',
    'dock3': 'Dock 3',
    'matrice4seriesbattery': 'Matrice 4 Series Battery',
    'matrice4dseriesbattery': 'Matrice 4D Series Battery',
    'matrice4dbatteries': 'Matrice 4D Series Battery',
    'matrice4seriespropellers': 'Matrice 4 Series Propellers',
    'matrice4serieslownoisepropellers': 'Matrice 4 Series Low-Noise Propellers',
    'matrice4seriespropellerguard': 'Matrice 4 Series Propeller Guard',
    'matrice4seriescharginghub': 'Charging Hub (200W)',
    'manifold3': 'Manifold 3', 'manifold3accessorykit': 'Manifold 3 Accessory Kit',
    'manifold3accessorykitmatrice400': None,          # 报价表只收了 M4 系列版本
    'matrice400dualgimbalconnector': 'Dual Gimbal Connector',
    'matrice400gimbaldamper': 'Gimbal Damper',
    '240wpoweradapter': '240W Power Adapter',
    'mavic3enterprisebatterykit': 'Mavic 3 Enterprise Battery Kit',
    'mavic3enterprisebattery3pack': 'Mavic 3 Enterprise Battery Kit',
    'mavic3enterpriseseriespart05batterykit': 'Mavic 3 Enterprise Battery Kit',
    'mavic3enterpriseseriespart03propellers': 'Mavic 3 Enterprise Propellers',
    'mavic3enterprisepropellerspartno3': 'Mavic 3 Enterprise Propellers',
    'matrice30seriespart08tb30intelligentflightbattery': 'TB30 Intelligent Flight Battery',
    'matrice4dserieslownoiseantilcepropellers': 'Anti-Ice Propellers',
    'matrice4dserieslownoiseantiicepropellers': 'Anti-Ice Propellers',
    # 组合套装 / 报价表未收录
    'm4tdrcplus2': None, 'm4tdrcplus2背包': None, 'matrice4tdrcplus2': None,
    'matrice4tdrcplus2背包': None,
    'dock3vehiclemountedgimbalmount': None,
    'matrice400thirdgimbalconnector': None,
    'mavic4dairframe': None,
    'mavic3multispectral': None,
    'matricem30t': None, 'm30t': None, 'm3e': None,
}


def alias_lookup(s):
    """返回 ('manual', None) / ('target', 报价表产品名子串) / None"""
    cm = compact(s)
    keys = [cm, cm[3:]] if cm.startswith('dji') else [cm]
    for k in keys:
        if k in ALIAS:
            v = ALIAS[k]
            return ('manual', None) if v is None else ('target', v)
    return None


def pick_best(cands):
    """同名子串命中多个时，取名称最短的那个（最精确）"""
    return sorted(cands, key=lambda q: (len(norm(q['产品名'])), norm(q['产品名'])))[0]


def match(model, quote, depth=0):
    a = alias_lookup(model)
    if a:
        how, v = a
        if how == 'manual':
            return ('manual', None)
        cv = compact(v)
        cands = [q for q in quote if cv and cv in compact(q['产品名'])]
        if cands:
            return ('alias', pick_best(cands))
    if '/' in model and depth < 2:
        first = model.split('/')[0].strip()
        if first:
            a1 = alias_lookup(first)
            if a1 and a1[0] == 'manual':
                return ('manual', None)
            how, q = match(first, quote, depth + 1)
            if q:
                return ('slash', q)
            if how == 'manual':
                return ('manual', None)
    nm = norm(model)
    best = []
    for q in quote:
        nq = norm(q['产品名'])
        if not nq:
            continue
        if nm == nq:
            return ('exact', q)
        if nq in nm or nm in nq:
            best.append(q)
    if best:
        return ('contains', pick_best(best))
    toks = set(re.findall(r'[a-z]\d+[a-z]*|\d{3,}', nm))
    for t in toks:
        if len(t) < 3:
            continue
        for q in quote:
            if t in compact(q['产品名']):
                return ('token', q)
    return ('unmatched', None)


def main():
    quote = load_quote()
    print('报价表产品数:', len(quote))
    deals = list(csv.DictReader(open(P, encoding='utf-8-sig')))
    models = sorted(set(r['产品型号'] for r in deals))
    out, stat = {}, {}
    for m in models:
        how, q = match(m, quote)
        stat[how] = stat.get(how, 0) + 1
        out[m] = {'how': how, 'match': q['产品名'] if q else None,
                  'price': q['价格'] if q else None,
                  'min': q['最低售价'] if q else None}
    print('匹配方式统计:', stat)
    print('\n=== 需要人工定价的型号 ===')
    for m, v in out.items():
        if v['how'] in ('unmatched', 'manual'):
            print('  %s' % m)
    json.dump(out, open(os.path.join(config.DATA_DIR, 'model_match.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)


if __name__ == '__main__':
    main()
