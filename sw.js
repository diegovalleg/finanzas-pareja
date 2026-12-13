/* Finanzas en pareja: permite instalar la app y abrirla sin internet.
   Sube el número de VERSION cuando cambies index.html para forzar la actualización. */
const VERSION = 'fp-v5';
const BASE = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './icon-180.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(BASE)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;            // los datos (POST a Google) nunca se guardan aquí
  const url = new URL(req.url);

  // Archivos de la app: primero internet (para tener la última versión), si no hay, la copia guardada.
  if (url.origin === location.origin) {
    e.respondWith(
      fetch(req)
        .then(r => { if (r.ok) { const c = r.clone(); caches.open(VERSION).then(k => k.put(req, c)); } return r; })
        .catch(() => caches.match(req, { ignoreSearch: true }).then(r => r || caches.match('./index.html')))
    );
    return;
  }

  // Tipografías de Google: la copia guardada primero.
  if (url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com') {
    e.respondWith(
      caches.match(req).then(hit => hit || fetch(req).then(r => {
        const c = r.clone(); caches.open(VERSION).then(k => k.put(req, c)); return r;
      }))
    );
  }
});
