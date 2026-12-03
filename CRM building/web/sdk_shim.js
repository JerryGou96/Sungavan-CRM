/* CRM 本地 SDK 兼容层
 * ------------------------------------------------------------------
 * 原页面运行在 WorkBuddy 工作台，靠平台注入的 window.__SMART_PAGE__.database
 * 读写 14 张资料库表。本文件用本地 REST API 复刻这 5 个方法，使同一份
 * crm.html 脱离平台也能工作，页面代码一行都不用改。
 *
 * 契约（与原 SDK 一致）：
 *   query({databaseId,pageSize,startCursor,sorts}) -> {results,nextCursor,hasMore}
 *   addRecord({databaseId,properties})             -> Promise
 *   updateRecord({databaseId,recordId,properties}) -> Promise
 *   getSchema({databaseId}) -> {properties:[{name,type,config:{options}}]}
 *   onUpdated(cb) -> 数据变化时回调 {databaseIds:[...]}
 */
(function () {
  'use strict';

  function post(path, body) {
    return fetch(path, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body || {})
    }).then(function (r) {
      if (!r.ok) { throw new Error('API ' + path + ' -> HTTP ' + r.status); }
      return r.json();
    });
  }

  var ALL_IDS = [
    'mAieGRu9CJg5tFtnDDZpxF', 'pmbpu6H9ZTEOasM7J80G2C',
    'TeGqPobi3s1st7GoF3PeBY', 'MBjGrKW7bzSzgA8xtPrtN9',
    'H12PKOWDKYUftu2Nn8DT6M', 'CLOP7O2vBoAjIy7yprrSsE',
    '1aFO35ueh09KWblR7yaYgC', 'sZIhhk2Ygvup8aizFSxqG6',
    'vMQAYp289t0314apSGjTqc', '9JEOGEMv35eJZNyGI0mHTv',
    'jIXlg2aJKBM5pYv1XOA6IB', 'ajjVseYOLbM5U8o7YAZDIZ',
    'b2G9Di3TqZTOpUwAcv2mU0', 'PGo4Y4n2WiFGh1UEpXgZbl'
  ];

  var listeners = [];
  var lastVersion = null;

  // 轮询版本号来模拟原平台的 onUpdated 推送（本地无 websocket，2 秒足够）
  function poll() {
    fetch('/api/db/version', { cache: 'no-store' })
      .then(function (r) { return r.json(); })
      .then(function (d) {
        var v = d.version;
        if (lastVersion !== null && v !== lastVersion) {
          var payload = { databaseIds: ALL_IDS.slice() };
          listeners.forEach(function (cb) {
            try { cb(payload); } catch (e) { console.error('[onUpdated]', e); }
          });
        }
        lastVersion = v;
      })
      .catch(function () { /* 服务未就绪时静默重试 */ });
  }
  setInterval(poll, 2000);
  poll();

  var database = {
    query: function (p) { return post('/api/db/query', p); },
    addRecord: function (p) { return post('/api/db/add', p); },
    updateRecord: function (p) { return post('/api/db/update', p); },
    deleteRecord: function (p) {
      return post('/api/db/purge', { databaseId: p && p.databaseId });
    },
    getSchema: function (p) { return post('/api/db/schema', p); },
    onUpdated: function (cb) {
      if (typeof cb === 'function') { listeners.push(cb); }
      return function () {
        var i = listeners.indexOf(cb);
        if (i >= 0) { listeners.splice(i, 1); }
      };
    }
  };

  window.__SMART_PAGE__ = window.__SMART_PAGE__ || {};
  window.__SMART_PAGE__.database = database;
  window.__CRM_LOCAL__ = true;
})();
