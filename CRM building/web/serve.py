#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CRM 本地 Web 服务：Python 标准库实现，零第三方 Web 框架依赖。

启动：
    python3 web/serve.py
然后浏览器打开 http://127.0.0.1:8765

它做两件事：
  1. 把 src/crm.html 原样提供给浏览器，并在 <head> 注入 sdk_shim.js，
     用本地 REST API 模拟原 WorkBuddy 页面的 window.__SMART_PAGE__.database。
  2. 提供 /api/db/* 接口，读写本地 SQLite（src/local_db.py）。

页面文件本身不做任何修改 —— 同一份 crm.html 既能在本服务里跑，
也能继续贴回 WorkBuddy 发布页使用。
"""
import json
import os
import sys
import traceback
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

WEB_DIR = os.path.dirname(os.path.abspath(__file__))
PKG_DIR = os.path.dirname(WEB_DIR)
SRC_DIR = os.path.join(PKG_DIR, 'src')
sys.path.insert(0, SRC_DIR)

import config          # noqa: E402
import local_db        # noqa: E402

HTML_PATH = os.path.join(SRC_DIR, 'crm.html')
SHIM_PATH = os.path.join(WEB_DIR, 'sdk_shim.js')


def build_html():
    """把 SDK 兼容层注入到页面 head，页面其余部分保持原样。"""
    with open(HTML_PATH, encoding='utf-8') as f:
        html = f.read()
    tag = '<script src="/sdk_shim.js"></script>'
    if tag in html:
        return html
    if '</head>' in html:
        return html.replace('</head>', '  ' + tag + '\n</head>', 1)
    return tag + '\n' + html


class Handler(BaseHTTPRequestHandler):
    server_version = 'CRMStandalone/1.0'

    def log_message(self, fmt, *args):
        # 静默常规访问日志，只打印错误
        pass

    def _send(self, code, body, ctype='application/json; charset=utf-8'):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode('utf-8')
        elif isinstance(body, str):
            body = body.encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(body)

    def _body(self):
        n = int(self.headers.get('Content-Length') or 0)
        if not n:
            return {}
        raw = self.rfile.read(n).decode('utf-8')
        try:
            return json.loads(raw)
        except ValueError:
            return {}

    # ---------------- GET ----------------

    def do_GET(self):
        path = urlparse(self.path).path
        try:
            if path in ('/', '/index.html', '/crm.html'):
                return self._send(200, build_html(), 'text/html; charset=utf-8')
            if path == '/sdk_shim.js':
                with open(SHIM_PATH, encoding='utf-8') as f:
                    return self._send(200, f.read(),
                                      'application/javascript; charset=utf-8')
            if path == '/api/health':
                return self._send(200, {'ok': True, 'backend': config.DB_BACKEND,
                                       'db': config.DB_PATH})
            if path == '/api/db/version':
                return self._send(200, {'version': local_db.version()})
            if path == '/api/tables':
                return self._send(200, [
                    {'key': t['key'], 'name': t['name'], 'id': t['id'],
                     'rows': local_db.count(t['id']), 'fields': len(t['fields'])}
                    for t in local_db.all_tables()])
            if path == '/api/db/schema':
                did = (urlparse(self.path).query or '').replace('databaseId=', '')
                return self._send(200, local_db.get_schema(did))
            # 静态资源（若页面后续拆出 css/js）
            rel = path.lstrip('/')
            fp = os.path.join(SRC_DIR, rel)
            if rel and os.path.isfile(fp) and os.path.commonpath(
                    [os.path.abspath(fp), SRC_DIR]) == SRC_DIR:
                with open(fp, 'rb') as f:
                    return self._send(200, f.read(), self._ctype(fp))
            return self._send(404, {'error': 'not found', 'path': path})
        except Exception as e:
            traceback.print_exc()
            return self._send(500, {'error': str(e)})

    @staticmethod
    def _ctype(path):
        if path.endswith('.js'):
            return 'application/javascript; charset=utf-8'
        if path.endswith('.css'):
            return 'text/css; charset=utf-8'
        if path.endswith(('.png', '.jpg', '.svg')):
            return 'image/png'
        return 'application/octet-stream'

    # ---------------- POST ----------------

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            p = self._body()
            if path == '/api/db/query':
                return self._send(200, local_db.query(
                    p.get('databaseId') or p.get('database_id'),
                    page_size=p.get('pageSize') or p.get('page_size') or 200,
                    start_cursor=p.get('startCursor') or p.get('start_cursor'),
                    sorts=p.get('sorts')))
            if path == '/api/db/add':
                res = local_db.add(p.get('databaseId') or p.get('database_id'),
                                   [p.get('properties') or {}])
                return self._send(200, {'success': True, 'results': res['results']})
            if path == '/api/db/update':
                res = local_db.update(
                    p.get('databaseId') or p.get('database_id'),
                    [{'record_id': p.get('recordId') or p.get('record_id'),
                      'properties': p.get('properties') or {}}])
                return self._send(200, {'success': True, 'results': res['results']})
            if path == '/api/db/schema':
                return self._send(200, local_db.get_schema(
                    p.get('databaseId') or p.get('database_id')))
            if path == '/api/db/purge':
                return self._send(200, {'deleted': local_db.purge(
                    p.get('databaseId') or p.get('database_id'))})
            return self._send(404, {'error': 'not found', 'path': path})
        except Exception as e:
            traceback.print_exc()
            return self._send(500, {'error': str(e)})


def main():
    config.ensure_dirs()
    local_db.init_db(verbose=False)
    srv = ThreadingHTTPServer((config.WEB_HOST, config.WEB_PORT), Handler)
    url = 'http://%s:%d' % (config.WEB_HOST, config.WEB_PORT)
    print('CRM 本地服务已启动：%s' % url)
    print('数据库：%s' % config.DB_PATH)
    print('表数量：%d（当前各表行数见 %s/api/tables）' %
          (len(local_db.all_tables()), url))
    print('按 Ctrl+C 停止\n')
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print('\n已停止')
        srv.shutdown()


if __name__ == '__main__':
    main()
