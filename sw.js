// La Bàn Kênh – service worker 2026-12-02-0724: vỏ ứng dụng chạy offline, dữ liệu luôn lấy mới
const C = 'lbk-2026-12-02-0724', SHELL = ['./', 'index.html', 'manifest.webmanifest', 'icons/logo.svg', 'icons/icon-192.png', 'demo-data.json'];
self.addEventListener('install', e => { self.skipWaiting(); e.waitUntil(caches.open(C).then(c => c.addAll(SHELL))); });
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== C).map(x => caches.delete(x)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(fetch(e.request, {cache: 'no-cache'}).then(r => { const cp = r.clone(); caches.open(C).then(c => c.put(e.request, cp)); return r; }).catch(() => caches.match(e.request)));
});
