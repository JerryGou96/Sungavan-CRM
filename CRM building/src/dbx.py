# -*- coding: utf-8 -*-
"""资料库访问适配层：保持与原 WorkBuddy 版完全相同的函数签名。

CRM_DB_BACKEND=local（默认）→ 本地 SQLite，零外部依赖、开箱即用。
CRM_DB_BACKEND=workbuddy   → 回迁到原 WorkBuddy 资料库插件 CLI（需本机已登录 WorkBuddy）。

原脚本里的 `dbx.call('query_database_record', {...})` 等调用无需改动即可工作。
"""
import glob
import json
import os
import subprocess

import config
import local_db

BACKEND = config.DB_BACKEND
META_KEYS = ('security_notice', 'extra_identity_context')


# ---------------- 本地后端 ----------------

def _local_call(name, payload):
    db_id = payload.get('database_id')
    if name == 'query_database_record':
        r = local_db.query(
            db_id,
            page_size=payload.get('page_size', 200),
            start_cursor=payload.get('start_cursor') or payload.get('cursor'),
            sorts=payload.get('sorts'),
        )
        # 同时提供两套键，兼容页面(camelCase)与 Python 脚本(snake_case)
        return {
            'results': r['results'],
            'nextCursor': r['nextCursor'], 'hasMore': r['hasMore'],
            'next_cursor': r['nextCursor'], 'has_more': r['hasMore'],
        }
    if name in ('batch_add_database_records', 'add_database_record'):
        return local_db.add(db_id, payload.get('records') or [],
                            batch=payload.get('batch', 20))
    if name == 'batch_update_database_records':
        return local_db.update(db_id, payload.get('records') or [],
                               batch=payload.get('batch', 20))
    if name == 'batch_delete_database_records':
        return local_db.delete(db_id, payload.get('record_ids') or [],
                               batch=payload.get('batch', 50))
    if name in ('get_database_schema', 'get_schema'):
        return local_db.get_schema(db_id)
    if name == 'add_database_field':
        # 本地版字段由 schema/tables.json 定义，无需运行时加字段；返回成功以免调用方报错
        return {'success': True, 'noop': True}
    if name == 'purge_database':
        return {'deleted': local_db.purge(db_id)}
    raise RuntimeError('本地后端不支持的资料库操作：%s' % name)


# ---------------- 原 WorkBuddy 后端（可选，仅原环境可用） ----------------

def _skill_lib():
    pat = os.path.expanduser(
        '~/.workbuddy/plugins/cache/workbuddy-builtin/skill-library/*/database')
    hits = sorted(glob.glob(pat))
    if not hits:
        raise RuntimeError('未找到 WorkBuddy 资料库插件（pattern=%s）。'
                           '本地版请用 CRM_DB_BACKEND=local' % pat)
    return hits[-1]


def cli_path(name):
    hits = sorted(glob.glob('%s/%s.py' % (_skill_lib(), name)))
    if not hits:
        raise RuntimeError('未找到资料库 CLI: %s' % name)
    return hits[-1]


def _remote_call(name, payload, timeout=180):
    proc = subprocess.run(['python3', cli_path(name), '--stdin'],
                          input=json.dumps(payload, ensure_ascii=False),
                          capture_output=True, text=True, timeout=timeout)
    try:
        data = json.loads(proc.stdout)
    except Exception:
        raise RuntimeError('%s 返回非 JSON: %s' % (name, proc.stdout[:300]))
    if isinstance(data, dict):
        for k in META_KEYS:
            data.pop(k, None)
        if data.get('error'):
            raise RuntimeError('%s 失败: %s' % (name, data['error']))
    return data


# ---------------- 统一入口 ----------------

def call(name, payload, timeout=180):
    if BACKEND == 'local':
        return _local_call(name, payload)
    return _remote_call(name, payload, timeout)


def query(db_id, page_size=500):
    return call('query_database_record',
                {'database_id': db_id, 'page_size': page_size})


def schema(db_id):
    return call('get_database_schema', {'database_id': db_id}).get('properties', [])


def query_all(db_id, page_size=200):
    """按游标翻页取全表（原平台单页上限 200，必须翻页）。"""
    rows, cursor = [], None
    for _ in range(200):
        r = call('query_database_record',
                 {'database_id': db_id, 'page_size': page_size,
                  'start_cursor': cursor} if cursor else
                 {'database_id': db_id, 'page_size': page_size})
        rows.extend(r.get('results') or [])
        cursor = r.get('next_cursor') or r.get('nextCursor')
        if not (r.get('has_more') or r.get('hasMore')) or not cursor:
            break
    return rows


def add(db_id, records, batch=20):
    ok = 0
    for i in range(0, len(records), batch):
        res = call('batch_add_database_records',
                   {'database_id': db_id, 'records': records[i:i + batch]})
        ok += sum(1 for x in (res.get('results') or []) if x.get('success'))
    return ok


def update(db_id, patches, batch=20):
    ok = 0
    for i in range(0, len(patches), batch):
        res = call('batch_update_database_records',
                   {'database_id': db_id, 'records': patches[i:i + batch]})
        ok += sum(1 for x in (res.get('results') or []) if x.get('success'))
    return ok


def delete(db_id, record_ids, batch=50):
    ok = 0
    for i in range(0, len(record_ids), batch):
        res = call('batch_delete_database_records',
                   {'database_id': db_id, 'record_ids': record_ids[i:i + batch]})
        ok += sum(1 for x in (res.get('results') or []) if x.get('success'))
    return ok


def purge(db_id):
    rows = query_all(db_id, page_size=200)
    ids = [r.get('record_id') for r in rows if r.get('record_id')]
    return delete(db_id, ids) if ids else 0
