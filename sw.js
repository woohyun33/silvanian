// 우리집 실바니안 장부 — 앱 화면 캐시
// 저장해 둔 화면을 바로 보여주고, 새 버전은 뒤에서 받아 두었다가 다음에 열 때 적용해요.
// (구글 시트 요청·외부 사이트 요청은 건드리지 않아요)
var CACHE = 'sylv-v1-3';
var SHELL = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './apple-touch-icon.png', './qrcode.js', './jsQR.js'];
self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(SHELL); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var req = e.request;
  var url = new URL(req.url), home = new URL('./', self.location).pathname;
  if (req.method !== 'GET' || url.origin !== self.location.origin) return;
  if (url.pathname.indexOf(home + 'versions/') === 0) return; // 예전 버전 백업은 그대로 열기
  var key = (req.mode === 'navigate' && url.pathname === home) ? './index.html' : req;
  e.respondWith(caches.open(CACHE).then(function (cache) {
    return cache.match(key, { ignoreSearch: true }).then(function (cached) {
      var net = fetch(req).then(function (res) {
        if (res && res.ok) cache.put(key, res.clone());
        return res;
      }).catch(function () { return cached; });
      if (cached) { e.waitUntil(net); return cached; }
      return net;
    });
  }));
});
