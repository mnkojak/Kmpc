// Offline cache for the price-checker screen. Network first, cache as fallback.
var CACHE = 'kojak-pc-v1';
var CORE = ['./', 'index.html', 'config.js', 'logo-full.png', 'logo-icon.png', 'manifest.webmanifest'];

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(CORE); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var url = new URL(e.request.url);
  if (e.request.method !== 'GET') return;
  // never cache the price API; the page keeps its own copy of the data
  if (url.hostname.indexOf('script.google') > -1 || url.hostname.indexOf('googleusercontent') > -1) return;
  e.respondWith(
    fetch(e.request).then(function (res) {
      if (res && (res.ok || res.type === 'opaque')) {
        var copy = res.clone();
        caches.open(CACHE).then(function (c) { c.put(e.request, copy); });
      }
      return res;
    }).catch(function () { return caches.match(e.request, { ignoreSearch: true }); })
  );
});
