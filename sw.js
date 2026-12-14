// Owner app service worker: keeps the app installable and loads its files offline.
// Bookings data is never cached; it always comes live from Firebase.
const V = 'owner-v3';
const SHELL = ['owner.html', 'owner.webmanifest', 'icon-192.png', 'icon-512.png', 'logo-full.png', 'logo-mark-white.png', 'firebase-config.js'];
const OWN = /(owner\.html|owner\.webmanifest|icon-\d+\.png|logo-[a-z-]+\.png|firebase-config\.js)$/;

self.addEventListener('install', e => {
  // cache each file on its own, so one missing file can never stop the app from installing
  e.waitUntil(caches.open(V).then(c => Promise.allSettled(SHELL.map(f => c.add(f)))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== V).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET') return;
  const u = new URL(r.url);
  if (u.origin !== location.origin || !OWN.test(u.pathname)) return;   // everything else goes straight to the network
  e.respondWith(
    fetch(r).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(V).then(c => c.put(u.pathname, copy)); }
      return res;
    }).catch(() => caches.match(u.pathname).then(m => m || caches.match('owner.html')))
  );
});
