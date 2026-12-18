/* Fahrrapport – Service Worker: hält das Tool für den Offline-Start bereit.
   Es werden nur die Dateien des Tools gespeichert, nie Fahrten oder andere Eingaben. */
const CACHE = 'fahrrapport-0.21';
const FILES = ['./', 'index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k.startsWith('fahrrapport-') && k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;
  if (req.mode === 'navigate') {
    // Seite: zuerst aus dem Netz (neueste Version), ohne Netz aus dem Speicher
    e.respondWith(fetch(req).then(r => {
      const copy = r.clone();
      caches.open(CACHE).then(c => c.put('index.html', copy));
      return r;
    }).catch(() => caches.match('index.html').then(r => r || caches.match('./'))));
    return;
  }
  // Symbole und Manifest: zuerst aus dem Speicher
  e.respondWith(caches.match(req).then(r => r || fetch(req)));
});
