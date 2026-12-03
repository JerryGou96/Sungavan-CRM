# -*- coding: utf-8 -*-
"""本地 SQLite 数据层：替代 WorkBuddy 云端资料库，零外部服务依赖。

设计要点
--------
* 一张通用 `records` 表存所有 14 张逻辑表，properties 以 JSON 保存，
  这样新增字段/改字段无需 ALTER TABLE，和原资料库的「无 schema 约束」行为一致。
* 记录主键同时暴露 `_id`（页面 SDK 契约）与 `record_id`（Python 脚本侧契约）。
* 分页 cursor 用整数偏移量字符串，语义与原 SDK 的 next_cursor 一致。
* 单页上限不做 200 的硬限制，但 query 仍按 pageSize 分页，兼容页面 loadAll 的翻页循环。
* `get_schema` 返回页面 `db.getSchema` 期望的结构（含 select 的 config.options）。
"""
import json
import os
import sqlite3
import threading
import uuid

import config

_lock = threading.RLock()
_SCHEMA_CACHE = None

# WorkBuddy 资料库 CLI 写入时使用 {类型: 值} 包装，读取时返回扁平值。
# 本地版统一在落库前解包，保证「写包装 / 读扁平」的契约与云端一致。
_VALUE_KEYS = {
    'text', 'number', 'currency', 'date', 'select', 'multi_select',
    'phone', 'phone_number', 'email', 'url', 'checkbox', 'formula',
    'relation', 'created_time', 'last_edited_time', 'person', 'file', 'rollup',
}


def _unwrap(v):
    if isinstance(v, dict) and len(v) == 1:
        k = next(iter(v))
        if k in _VALUE_KEYS:
            inner = v[k]
            if isinstance(inner, dict) and ('start' in inner or 'end' in inner):
                return inner.get('start') or inner.get('end')
            return inner
    # url/多值字段常以 [{'link':..,'text':..}] 形式出现
    if isinstance(v, list) and v and all(isinstance(x, dict) for x in v):
        if all('link' in x for x in v):
            return v[0].get('link') or v[0].get('text')
        if all('text' in x for x in v):
            return [x.get('text') for x in v]
    return v


def normalize_props(props):
    """把 {'字段': {'text': v}} 解包成 {'字段': v}；已是扁平值则原样返回。"""
    if not isinstance(props, dict):
        return {}
    return {k: _unwrap(v) for k, v in props.items()
            if k not in ('_id', 'record_id', 'id')}



def _conn():
    config.ensure_dirs()
    c = sqlite3.connect(config.DB_PATH, timeout=30)
    c.row_factory = sqlite3.Row
    c.execute('''CREATE TABLE IF NOT EXISTS records (
                    _id TEXT PRIMARY KEY,
                    database_id TEXT NOT NULL,
                    properties TEXT NOT NULL,
                    created_at TEXT,
                    updated_at TEXT)''')
    c.execute('CREATE INDEX IF NOT EXISTS idx_records_db ON records(database_id)')
    c.execute('CREATE TABLE IF NOT EXISTS meta (k TEXT PRIMARY KEY, v TEXT)')
    return c


def _now():
    import datetime
    return datetime.datetime.now().isoformat(timespec='seconds')


def _schema():
    global _SCHEMA_CACHE
    if _SCHEMA_CACHE is None:
        with open(config.SCHEMA_PATH, encoding='utf-8') as f:
            _SCHEMA_CACHE = json.load(f)
    return _SCHEMA_CACHE


def table_by_id(db_id):
    for t in _schema()['tables']:
        if t['id'] == db_id:
            return t
    return None


def table_by_key(key):
    for t in _schema()['tables']:
        if t['key'] == key:
            return t
    return None


def all_tables():
    return _schema()['tables']


# ---------- 版本号：供页面 onUpdated 轮询感知变更 ----------

def version():
    with _lock, _conn() as c:
        row = c.execute("SELECT v FROM meta WHERE k='version'").fetchone()
        return int(row['v']) if row else 0


def _bump(c):
    v = version_unlocked(c) + 1
    c.execute("INSERT INTO meta(k,v) VALUES('version',?) "
              "ON CONFLICT(k) DO UPDATE SET v=excluded.v", (str(v),))


def version_unlocked(c):
    row = c.execute("SELECT v FROM meta WHERE k='version'").fetchone()
    return int(row['v']) if row else 0


# ---------- 读 ----------

def _rows_for(db_id):
    with _conn() as c:
        rows = c.execute('SELECT _id, properties FROM records WHERE database_id=?',
                         (db_id,)).fetchall()
    out = []
    for r in rows:
        try:
            props = json.loads(r['properties'])
        except Exception:
            props = {}
        props['_id'] = r['_id']
        props['record_id'] = r['_id']
        out.append(props)
    return out


def _sort_rows(rows, sorts):
    if not sorts:
        return rows
    for spec in reversed(sorts or []):
        prop = spec.get('property') or spec.get('name')
        desc = (spec.get('direction') or '').lower() == 'descending'
        if not prop:
            continue
        def key(r):
            v = r.get(prop)
            if v is None:
                return (1, '')
            if isinstance(v, (int, float)):
                return (0, v)
            return (0, str(v))
        rows.sort(key=key, reverse=desc)
    return rows


def _decode_cursor(cursor):
    if not cursor:
        return 0
    try:
        return max(0, int(cursor))
    except (TypeError, ValueError):
        return 0


def query(db_id, page_size=200, start_cursor=None, sorts=None):
    """返回 {'results': [...], 'nextCursor': str|None, 'hasMore': bool}"""
    try:
        size = max(1, int(page_size or 200))
    except (TypeError, ValueError):
        size = 200
    rows = _sort_rows(_rows_for(db_id), sorts)
    off = _decode_cursor(start_cursor)
    chunk = rows[off:off + size]
    nxt = off + size
    has_more = nxt < len(rows)
    return {
        'results': chunk,
        'nextCursor': str(nxt) if has_more else None,
        'hasMore': has_more,
    }


def count(db_id):
    with _conn() as c:
        return c.execute('SELECT COUNT(*) AS n FROM records WHERE database_id=?',
                         (db_id,)).fetchone()['n']


def get_schema(db_id):
    """页面 db.getSchema 期望：{properties:[{name,type,config:{options:[{id,text}]}}]}"""
    t = table_by_id(db_id)
    if not t:
        return {'properties': []}
    props = []
    for f in t['fields']:
        item = {'name': f['name'], 'type': f['type']}
        if f['type'] in ('select', 'multi_select'):
            opts = (t.get('select_options') or {}).get(f['name'], [])
            item['config'] = {'options': [
                {'id': 'opt_%d' % i, 'text': o} for i, o in enumerate(opts)]}
        props.append(item)
    return {'properties': props, 'name': t['name'], 'id': t['id']}


# ---------- 写 ----------

def add(db_id, records, batch=20):
    """records: [properties dict, ...] -> 返回 {'results':[{'success':True,'record_id':..}]}"""
    results = []
    with _lock, _conn() as c:
        for rec in records:
            if not isinstance(rec, dict):
                results.append({'success': False, 'error': 'record must be object'})
                continue
            props = normalize_props(rec)
            rid = uuid.uuid4().hex
            now = _now()
            c.execute('INSERT INTO records(_id,database_id,properties,created_at,updated_at) '
                      'VALUES(?,?,?,?,?)',
                      (rid, db_id, json.dumps(props, ensure_ascii=False), now, now))
            results.append({'success': True, 'record_id': rid})
        _bump(c)
    return {'results': results}


def update(db_id, patches, batch=20):
    """patches: [{'record_id':..,'properties':{..}}, ...]"""
    results = []
    with _lock, _conn() as c:
        for p in patches:
            rid = p.get('record_id') or p.get('_id') or p.get('id')
            props = p.get('properties') or {}
            if not rid:
                results.append({'success': False, 'error': 'missing record_id'})
                continue
            row = c.execute('SELECT properties FROM records WHERE _id=? AND database_id=?',
                            (rid, db_id)).fetchone()
            if not row:
                results.append({'success': False, 'error': 'record not found'})
                continue
            cur = json.loads(row['properties'])
            cur.update(normalize_props(props))
            c.execute('UPDATE records SET properties=?,updated_at=? WHERE _id=?',
                      (json.dumps(cur, ensure_ascii=False), _now(), rid))
            results.append({'success': True, 'record_id': rid})
        _bump(c)
    return {'results': results}


def delete(db_id, record_ids, batch=50):
    results = []
    with _lock, _conn() as c:
        for rid in record_ids:
            cur = c.execute('DELETE FROM records WHERE _id=? AND database_id=?',
                            (rid, db_id))
            results.append({'success': cur.rowcount > 0, 'record_id': rid})
        _bump(c)
    return {'results': results}


def purge(db_id):
    """清空整表（分页删除由调用方负责时也可用本函数一次性清干净）。"""
    with _lock, _conn() as c:
        cur = c.execute('DELETE FROM records WHERE database_id=?', (db_id,))
        _bump(c)
        return cur.rowcount


def replace_all(db_id, records, batch=20):
    """全量替换一张表（price_lib / unfulfilled_lib / 快照表用的「先清后写」语义）。"""
    n = purge(db_id)
    r = add(db_id, records, batch=batch)
    return {'deleted': n, 'added': sum(1 for x in r['results'] if x.get('success'))}


# ---------- 初始化 ----------

def init_db(verbose=True):
    """建库建表（空）。不写入任何业务数据。"""
    with _lock, _conn() as c:
        c.execute("INSERT INTO meta(k,v) VALUES('schema_version','1.0') "
                  "ON CONFLICT(k) DO NOTHING")
    if verbose:
        print('SQLite 初始化完成：%s' % config.DB_PATH)
        for t in all_tables():
            print('  %-6s %-24s %2d 字段  %d 行' %
                  (t['key'], t['name'], len(t['fields']), count(t['id'])))


if __name__ == '__main__':
    init_db()
