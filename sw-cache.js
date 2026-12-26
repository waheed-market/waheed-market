/* وحيد ماركت — app-shell cache for the PWA install.
   Stale-while-revalidate for same-origin GETs of the app shell only.
   Never intercepts POSTs, cross-origin requests, or the OneSignal SDK,
   and never touches push / notificationclick events (OneSignal owns those).
   /driver.html (وضع السائق) في القائمة عشان تفتح بسرعة على تليفون السائق؛
   بياناتها حية دايمًا (POST للخلفية مبيتخزنش)، والملف نفسه بيتجدد في الخلفية. */
var CACHE = 'waheed-market-v19';
var SHELL = [
  '/',
 '/index.html', '/driver.html', '/catalog.json', '/manifest.json',
  '/icons/icon-192.png', '/icons/icon-512.png',
  '/icons/icon-512-maskable.png', '/icons/apple-touch-icon.png',
  '/og-cover.jpg'
];

self.addEventListener('install', function (e) {
  e.waitUntil(
    caches.open(CACHE).then(function (c) {
      /* كل ملف لوحده: لو ملف واحد مش موجود لسه، الباقي يتخزن عادي */
      return Promise.all(SHELL.map(function (u) { return c.add(u).catch(function () {}); }));
    }).catch(function () {})
  );
  self.skipWaiting();
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(keys.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function (e) {
  if (e.request.method !== 'GET') return;
  var url;
  try { url = new URL(e.request.url); } catch (err) { return; }
  if (url.origin !== self.location.origin) return;
  if (SHELL.indexOf(url.pathname) === -1) return;
  e.respondWith(
    caches.match(e.request).then(function (cached) {
      var fetchPromise = fetch(e.request).then(function (res) {
        if (res && res.ok) {
          var copy = res.clone();
          caches.open(CACHE).then(function (c) { c.put(e.request, copy); });
        }
        return res;
      }).catch(function () { return cached; });
      return cached || fetchPromise;
    })
  );
});
