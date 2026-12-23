// Keeps the app shell available offline. Data always comes fresh from Google when online.
var CACHE = 'cos-v77', SDK_CACHE = 'jcos-sdk-v1';
var SHELL = ['./', './index.html', './agents.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './apple-touch-icon.png'];
self.addEventListener('install', function (e) { e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(SHELL); })); self.skipWaiting(); });
self.addEventListener('activate', function (e) { e.waitUntil(caches.keys().then(function (ks) { return Promise.all(ks.filter(function (k) { return k !== CACHE && k !== SDK_CACHE; }).map(function (k) { return caches.delete(k); })); })); self.clients.claim(); });
self.addEventListener('fetch', function (e) {
  var u = new URL(e.request.url);
  // Call code from esm.sh is pinned to fixed versions, so keep a copy on the phone (saves about 1s per call).
  if (e.request.method === 'GET' && u.hostname === 'esm.sh') {
    e.respondWith(caches.open(SDK_CACHE).then(function (c) { return c.match(e.request).then(function (hit) {
      return hit || fetch(e.request).then(function (r) { if (r.ok) c.put(e.request, r.clone()); return r; });
    }); }));
    return;
  }
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // Google calls go straight to the network
  var fresh = e.request.mode === 'navigate' || /\/(index\.html)?$/.test(u.pathname) ? fetch(e.request, {cache: 'no-cache'}) : fetch(e.request); // the app page always checks for a new version
  e.respondWith(fresh.then(function (r) { var copy = r.clone(); caches.open(CACHE).then(function (c) { c.put(e.request, copy); }); return r; }).catch(function () { return caches.match(e.request).then(function (r) { return r || caches.match('./index.html'); }); }));
});

// Push alerts (iOS 16.4+ home-screen app). Tapping one opens JCOS at the link it carries.
self.addEventListener('push', function (e) {
  var d = {};
  try { d = e.data ? e.data.json() : {}; } catch (x) { d = {body: e.data ? e.data.text() : ''}; }
  e.waitUntil(self.registration.showNotification(d.title || 'Chief of Staff', {
    body: d.body || '', tag: d.tag || undefined, icon: 'icon-192.png', badge: 'icon-192.png',
    data: {url: d.url || './'}
  }));
});
self.addEventListener('notificationclick', function (e) {
  e.notification.close();
  var url = new URL((e.notification.data && e.notification.data.url) || './', self.registration.scope).href;
  if (url.indexOf(self.registration.scope) !== 0) { e.waitUntil(self.clients.openWindow(url)); return; } // e.g. a Gmail link
  e.waitUntil(self.clients.matchAll({type: 'window', includeUncontrolled: true}).then(function (list) {
    for (var i = 0; i < list.length; i++) {
      var c = list[i];
      if (c.url.indexOf(self.registration.scope) === 0) {
        c.postMessage({open: url});
        return c.focus ? c.focus() : null;
      }
    }
    return self.clients.openWindow(url);
  }));
});
