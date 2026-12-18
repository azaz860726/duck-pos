// 1988東山鴨頭點貨：離線快取。改版時把 VERSION 加一，手機下次連網會自動更新。
const VERSION = 'duckstock-v4';
const SHELL = ['./', 'index.html', 'manifest.webmanifest', '../banner.jpg', '../icon-180.png', '../icon-192.png', '../icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('duckstock-') && k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  if (req.mode === 'navigate') {
    e.respondWith(fetch(req).then(r => { const c = r.clone(); caches.open(VERSION).then(x => x.put('index.html', c)); return r; })
      .catch(() => caches.open(VERSION).then(x => x.match('index.html'))));
    return;
  }
  e.respondWith(caches.open(VERSION).then(x => x.match(req)).then(hit => hit || fetch(req).then(r => {
    if (r.ok || r.type === 'opaque') { const c = r.clone(); caches.open(VERSION).then(x => x.put(req, c)); }
    return r;
  })));
});
