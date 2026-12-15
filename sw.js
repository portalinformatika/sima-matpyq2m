/* SIMA — Service Worker. Berkas statis: cache dulu (buka instan) + segarkan di latar belakang.
   Panggilan ke script.google.com (API) TIDAK PERNAH di-cache. Naikkan VERSI saat merilis agar cache lama dibuang. */
const VERSI = 'sima-v2.10.2';
const SHELL = ['./', './index.html', './css/style.css', './js/config.js', './js/app.js', './manifest.json', './icons/icon-192.png', './icons/icon-512.png'];
const CDN = /^https:\/\/(cdn\.jsdelivr\.net|cdnjs\.cloudflare\.com|fonts\.googleapis\.com|fonts\.gstatic\.com)\//;

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSI).then(c => Promise.all(SHELL.map(u => c.add(u).catch(() => { })))));
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSI).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET') return;                                   // POST (API) langsung ke jaringan
  const u = new URL(r.url);
  if (u.hostname.indexOf('script.google') >= 0 || u.hostname.indexOf('googleusercontent.com') >= 0) return;   // API: jangan disentuh
  if (u.origin !== self.location.origin && !CDN.test(r.url)) return;
  e.respondWith(caches.open(VERSI).then(async c => {
    const hit = await c.match(r, { ignoreSearch: r.mode === 'navigate' });
    const net = fetch(r).then(res => { if (res && (res.ok || res.type === 'opaque')) c.put(r, res.clone()); return res; }).catch(() => null);
    if (hit) { e.waitUntil(net); return hit; }                       // cache dulu, segarkan di belakang
    const res = await net;
    return res || (r.mode === 'navigate' ? c.match('./index.html') : Response.error());
  }));
});
