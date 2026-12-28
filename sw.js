const V = 'suivie-v27';
const ASSETS = ['/', '/index.html', '/style.css', '/app.js', '/seed.json', '/manifest.webmanifest', '/icon-192.png', '/icon-512.png', '/icon-maskable-512.png', '/apple-touch-icon.png', '/favicon.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(V).then(c => Promise.all(ASSETS.map(u => c.add(new Request(u, {cache: 'reload'}))))).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== V).map(x => caches.delete(x)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  const fromCache = () => caches.match(e.request, {ignoreSearch: true}).then(r => r || (e.request.mode === 'navigate' ? caches.match('/index.html') : Response.error()));
  e.respondWith(new Promise(resolve => {
    let done = false;
    const t = setTimeout(() => { if (!done) fromCache().then(r => { if (!done) { done = true; resolve(r); } }); }, 3500);
    fetch(e.request).then(res => {
      if (res.ok) { const c = res.clone(); caches.open(V).then(ca => ca.put(e.request, c)); }
      if (!done) { done = true; clearTimeout(t); resolve(res); }
    }).catch(() => { clearTimeout(t); fromCache().then(r => { if (!done) { done = true; resolve(r); } }); });
  }));
});
