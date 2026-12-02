/* Service worker — FP RSON (ไม่เก็บข้อมูลจาก Google Sheet ใด ๆ ในแคช) */
const CACHE = 'fp-2026-12-02-3';
const SHELL = ['./', 'index.html', 'dashboard.html', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch-icon.png', 'icons/favicon-32.png'];
const CDN = /^https:\/\/(fonts\.googleapis\.com|fonts\.gstatic\.com|cdn\.jsdelivr\.net|cdnjs\.cloudflare\.com)\//;
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.indexOf('fp-') === 0 && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request; if (r.method !== 'GET') return;
  const u = new URL(r.url);
  if (u.origin === location.origin) {
    if (/config\.js$/.test(u.pathname)) return;                       // ค่าตั้งค่า: ดึงจากเครือข่ายเสมอ
    if (r.mode === 'navigate' || /\.html$/.test(u.pathname)) {          // หน้าเว็บ: เครือข่ายก่อน ออฟไลน์ใช้แคช
      e.respondWith(fetch(r).then(res => { const c = res.clone(); caches.open(CACHE).then(x => x.put(r, c)); return res; })
        .catch(() => caches.match(r, { ignoreSearch: true }).then(m => m || caches.match('index.html'))));
      return;
    }
    e.respondWith(caches.match(r).then(m => m || fetch(r).then(res => { const c = res.clone(); caches.open(CACHE).then(x => x.put(r, c)); return res; })));
    return;
  }
  if (CDN.test(r.url)) e.respondWith(caches.match(r).then(m => m || fetch(r).then(res => { const c = res.clone(); caches.open(CACHE).then(x => x.put(r, c)); return res; })));
});
