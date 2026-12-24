/* KTV 會計系統 Service Worker
   策略：網路優先（network-first）——有網路永遠抓最新版，離線才用快取。
   絕不讓舊版卡住：index 不做 cache-first；新 SW 立即啟用並清掉舊快取。 */
var CACHE = 'ktv-pos-cache-v1';
var CORE = ['./index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png'];

self.addEventListener('install', function (e) {
  /* 新版 SW 不等待舊分頁關閉，立刻接手 */
  self.skipWaiting();
  e.waitUntil(
    caches.open(CACHE).then(function (c) {
      /* 逐檔快取，單檔失敗不擋安裝 */
      return Promise.all(CORE.map(function (u) {
        return c.add(u).catch(function () {});
      }));
    })
  );
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(keys.map(function (k) {
        return k === CACHE ? null : caches.delete(k); /* 清舊快取 */
      }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET') return; /* 同步/登入等 POST 直通，不快取 */
  var url;
  try { url = new URL(req.url); } catch (err) { return; }
  if (url.origin !== self.location.origin) return; /* Apps Script API 等跨域直通 */

  e.respondWith(
    fetch(req).then(function (res) {
      /* 網路優先：拿到最新版就回傳，並更新快取副本（版本檢查的 ?ver= 請求不存） */
      if (res && res.ok && !/[?&]ver=/.test(url.search)) {
        var copy = res.clone();
        caches.open(CACHE).then(function (c) { c.put(req, copy); }).catch(function () {});
      }
      return res;
    }).catch(function () {
      /* 離線：用快取；導覽請求退回快取的 index.html */
      return caches.match(req, { ignoreSearch: true }).then(function (hit) {
        if (hit) return hit;
        if (req.mode === 'navigate') return caches.match('./index.html', { ignoreSearch: true });
        return Response.error();
      });
    })
  );
});

/* 頁面點「更新」時可要求清快取 */
self.addEventListener('message', function (e) {
  if (e.data && e.data.type === 'CLEAR_CACHE') {
    e.waitUntil(caches.keys().then(function (keys) {
      return Promise.all(keys.map(function (k) { return caches.delete(k); }));
    }));
  }
});
