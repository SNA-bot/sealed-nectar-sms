// Minimal service worker: makes the app installable. It always tries the network first,
// so the school always gets the newest version; the saved copy is only a fallback.
const V = 'sna-sms-v1';
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((k) => Promise.all(k.filter((x) => x !== V).map((x) => caches.delete(x)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const r = e.request, u = new URL(r.url);
  if (r.method !== 'GET' || u.origin !== location.origin) return; // database and other sites are never touched
  e.respondWith(
    fetch(r).then((res) => {
      if (res.ok && (r.mode === 'navigate' || /\.(js|css|png|svg|woff2?)$/.test(u.pathname))) {
        const copy = res.clone(); caches.open(V).then((c) => c.put(r, copy));
      }
      return res;
    }).catch(() => caches.match(r).then((h) => h || caches.match('/')))
  );
});
