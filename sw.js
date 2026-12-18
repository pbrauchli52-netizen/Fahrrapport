/* Fahrrapport – Service Worker: hält das Tool für den Offline-Start bereit.
   Gespeichert werden nur die Dateien des Tools, nie Fahrten oder andere Eingaben. */
const CACHE = 'fahrrapport-0.23';
const FILES = ['./', 'index.html', 'app.js?v=0.23', 'style.css?v=0.23', 'lib/jspdf.umd.min.js?v=0.23',
  'lib/jszip.min.js?v=0.23', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png',
  'apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});

// alte Versionen aus dem Speicher entfernen
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k.startsWith('fahrrapport-') && k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

// zuerst aus dem Netz (neueste Version), ohne Netz aus dem Speicher
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;
  e.respondWith(fetch(req).then(r => {
    if (r.ok) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
    return r;
  }).catch(() => caches.match(req).then(r => r || (req.mode === 'navigate' ? caches.match('index.html') : undefined))));
});
