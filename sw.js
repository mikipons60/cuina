/* Desa només els fitxers de l'app (no les dades) perquè arrenqui ràpid i sense connexió. */
var V = 'cuina-v3';
var FILES = ['./', 'index.html', 'style.css', 'config.js', 'core.js', 'app.js', 'manifest.webmanifest'].concat(['acomp', 'airfryer', 'aliments', 'altres', 'amanides', 'aperitiu', 'app-180', 'app-192', 'app-512', 'app-maskable-512', 'arros', 'beguda', 'cafe', 'carns', 'carpeta', 'categories', 'colleccions', 'complements', 'compra', 'congelats', 'conserves', 'dolcos', 'embotits', 'especies', 'favorits', 'fruita', 'galetes', 'gelat', 'generic', 'higiene', 'lactics', 'llegums', 'llista', 'llocs', 'logo', 'neteja', 'nutricio', 'ous', 'pa', 'pasta', 'pastissos', 'peix', 'picar', 'plats', 'postres', 'primer', 'receptes', 'salses', 'segon', 'sense', 'sopa', 'temps', 'thermomix', 'vega', 'verdura', 'webs'].map(function (n) { return 'icons/' + n + '.png'; }));
self.addEventListener('install', function (e) { e.waitUntil(caches.open(V).then(function (c) { return c.addAll(FILES); }).then(function () { return self.skipWaiting(); })); });
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (ks) { return Promise.all(ks.filter(function (k) { return k.indexOf('cuina-') === 0 && k !== V; }).map(function (k) { return caches.delete(k); })); }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin || u.search.indexOf('code=') >= 0) return;
  var icon = u.pathname.indexOf('/icons/') >= 0;
  function net() { return fetch(e.request).then(function (r) { if (r.ok) { var cp = r.clone(); caches.open(V).then(function (c) { c.put(e.request, cp); }); } return r; }); }
  function mem() { return caches.open(V).then(function (c) { return c.match(e.request, { ignoreSearch: true }); }); }
  e.respondWith(icon ? mem().then(function (m) { return m || net(); }) : net().catch(function () { return mem().then(function (m) { return m || caches.match('index.html'); }); }));
});
