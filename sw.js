// شيت AI — service worker: instant second open, works offline, and still picks up new builds.
const V = 'sheetai-v11';
const PRECACHE = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './app.js', './lib-exceljs.js', './lib-pptx.js'];
self.addEventListener('install', (e) => { self.skipWaiting(); e.waitUntil(caches.open(V).then((c) => c.addAll(PRECACHE)).catch(() => {})); });
self.addEventListener('activate', (e) => { e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== V).map((k) => caches.delete(k)))).then(() => self.clients.claim()).then(() => self.clients.matchAll({ type: 'window' })).then((cs) => cs.forEach((c) => { try { c.navigate(c.url); } catch (err) {} }))); });
self.addEventListener('fetch', (e) => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  if (e.request.mode === 'navigate') {
    // stale-while-revalidate: open instantly from cache, refresh in the background
    // network-first: a new build shows on the first open; the cache still covers offline
    e.respondWith(fetch(e.request).then((res) => {
      const cp = res.clone(); caches.open(V).then((c) => c.put('./index.html', cp)); return res;
    }).catch(() => caches.match('./index.html')));
    return;
  }
  e.respondWith(caches.match(e.request).then((r) => r || fetch(e.request).then((res) => { const cp = res.clone(); caches.open(V).then((c) => c.put(e.request, cp)); return res; })));
});