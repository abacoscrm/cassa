// Keeps a copy of the app on the tablet so it opens without network. Sales data never passes through here.
const CACHE = 'abacos-20270102-110448';
const FILES = ['./', 'index.html', 'config.js', 'vendor/qrcode.js', 'vendor/xlsx.js', 'fonts/italiana-400.woff2', 'fonts/jost-300.woff2', 'fonts/jost-400.woff2', 'fonts/jost-500.woff2', 'fonts/jost-600.woff2', 'manifest.json', 'icon-180.png', 'icon-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;           // the Google calls go straight to the network
  // Network first and always re-checked with GitHub, so an update published on GitHub arrives at the next opening; the saved copy is the fallback.
  e.respondWith(fetch(e.request, { cache: 'no-cache' }).then(r => { const copy = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); return r; }).catch(() => caches.match(e.request).then(r => r || caches.match('index.html'))));
});
