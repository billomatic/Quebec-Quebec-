// Offline cache for the app's own files only. It never handles patient data:
// cards and acts live in the phone's storage, not in requests.
const CACHE = 'billing-cards';
const FILES = ['./', './index.html', './manifest.webmanifest', './icon-180.png', './icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => { e.waitUntil(self.clients.claim()); });

// With signal: check GitHub for the newest version first (up to 3 seconds), so updates show right away.
// No signal or too slow: open the copy saved on the phone.
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;
  e.respondWith((async () => {
    const cache = await caches.open(CACHE);
    const net = fetch(req.url, { cache: 'no-cache' })
      .then(r => { if (r && r.ok) { cache.put(req, r.clone()); return r; } })
      .catch(() => undefined);
    const saved = await cache.match(req, { ignoreSearch: true }) ||
                  (req.mode === 'navigate' ? await cache.match('./index.html') : undefined);
    if (!saved) return (await net) || new Response('Offline', { status: 503 });
    const quick = await Promise.race([net, new Promise(r => setTimeout(() => r(undefined), 3000))]);
    if (quick) return quick;
    e.waitUntil(net);
    return saved;
  })());
});
