/* HydraCompt 1.0 – service worker : ouverture instantanée et hors connexion.
   La page et les icônes viennent de la copie de l'appareil, mise à jour en arrière-plan. */
var V = 'hydracompt-v2';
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
    var root = u.pathname === '/compta/' || u.pathname === '/compta/index.html';
    var key = r.mode === 'navigate' ? (root ? './' : u.origin + u.pathname) : r;
    /* Ouverture instantanée : la copie de l'appareil répond tout de suite, la version du site la remplace en arrière-plan */
    var net = fetch(r).then(function (res) {
      if (res && res.ok) { var cp = res.clone(); caches.open(V).then(function (c) { c.put(key, cp); }); }
      return res;
    });
    e.respondWith(caches.match(key).then(function (m) {
      if (m) { e.waitUntil(net.catch(function () {})); return m; }
      return net.catch(function () { return root ? caches.match('./') : Response.error(); });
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
