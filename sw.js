/* Üçel Paketleme — service worker: kurulabilir uygulama + kabuk önbelleği. Veri istekleri önbelleğe alınmaz. */
const SURUM = 'ucel-paketleme-1.5.12';
const KABUK = ['./', './index.html', './manifest.json', './js/api.js', './js/liste.js', './js/okuyucu.js', './js/cikti.js', './js/app.js', './vendor/qrcode.js', './vendor/jsQR.js', './ucel-logo.png', './icon-192.png', './icon-512.png', './favicon-32.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(SURUM).then(c => c.addAll(KABUK).catch(() => {})).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(a => Promise.all(a.filter(k => k !== SURUM).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET') return;
  const u = new URL(r.url);
  if (u.origin !== self.location.origin) return;
  if (u.search || u.pathname.endsWith('surum.json')) return; // sürüm denetimi ve sorgulu adresler önbelleğe alınmaz
  // önce ağ (yeni sürüm hemen gelsin), ağ yoksa önbellek
  e.respondWith(fetch(new Request(r.url, { cache: 'no-cache', credentials: 'same-origin' })).then(y => {
    if (y && y.ok) { const k = y.clone(); caches.open(SURUM).then(c => c.put(r, k)); }
    return y;
  }).catch(() => caches.match(r).then(x => x || caches.match('./index.html'))));
});
