// Service worker EngHub: simpan halaman pelancar dan ikon sahaja.
// Data sistem sentiasa dimuat terus dari Google Apps Script, tidak disimpan di sini.
var CACHE = 'enghub-v3';
var FILES = ['./', './index.html', './manifest.json', './icon.svg', './icon-192.png', './icon-512.png', './icon-maskable-512.png', './apple-touch-icon.png', './favicon-32.png', './logo.png'];
self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(FILES); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (ks) {
    return Promise.all(ks.filter(function (k) { return k !== CACHE && (k.indexOf('enghub-') === 0 || k.indexOf('pwa-enghub') === 0); }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  // Rangkaian dahulu, cache jika luar talian.
  e.respondWith(fetch(e.request).then(function (r) {
    var c = r.clone(); caches.open(CACHE).then(function (ca) { ca.put(e.request, c); }); return r;
  }).catch(function () {
    return caches.open(CACHE).then(function (ca) { return ca.match(e.request, { ignoreSearch: true }).then(function (m) { return m || ca.match('./index.html'); }); });
  }));
});
