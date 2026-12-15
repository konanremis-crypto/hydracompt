/* HydraCompt 1.0 – service worker : ouverture rapide et hors connexion.
   La page et les icônes passent d'abord par le réseau (mises à jour immédiates),
   le cache ne sert que si Internet est coupé. */
var V = 'hydracompt-v1';
var SHELL = ['./', './manifest.json', './icon-192.png', './icon-512.png', './apple-touch-icon.png', './favicon-48.png'];
self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(V).then(function (c) { return c.addAll(SHELL); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (k) {
    return Promise.all(k.filter(function (n) { return n !== V; }).map(function (n) { return caches.delete(n); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var r = e.request;
  if (r.method !== 'GET') return;
  var u = new URL(r.url);
  if (u.origin === self.location.origin && u.pathname.indexOf('/compta/') === 0) {
    e.respondWith(fetch(r).then(function (res) {
      if (res && res.ok) { var cp = res.clone(); caches.open(V).then(function (c) { c.put(r.mode === 'navigate' ? './' : r, cp); }); }
      return res;
    }).catch(function () {
      return caches.match(r.mode === 'navigate' ? './' : r).then(function (m) { return m || caches.match('./'); });
    }));
    return;
  }
  if (u.hostname === 'www.gstatic.com' && u.pathname.indexOf('/firebasejs/') === 0) {
    e.respondWith(caches.open(V).then(function (c) {
      return c.match(r).then(function (m) {
        return m || fetch(r).then(function (res) { c.put(r, res.clone()); return res; });
      });
    }));
  }
});
