const CACHE = 'potreros-v2', FOTOS = 'potreros-fotos';   // solo se tocan cachés propios (el sitio es el mismo de la app de servicios)
const ARCHIVOS = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png', './lib/leaflet.js', './lib/leaflet.css'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ARCHIVOS)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('potreros-') && k !== CACHE && k !== FOTOS).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET') return;
  // fotos satelitales: lo guardado primero, para que el mapa se vea sin señal en la finca
  if (u.hostname === 'server.arcgisonline.com') {
    e.respondWith(caches.open(FOTOS).then(c => c.match(e.request).then(r => r || fetch(e.request).then(n => { if (n.ok || n.type === 'opaque') c.put(e.request, n.clone()); return n; }))));
    return;
  }
  if (u.origin !== location.origin) return;   // la API y el clima no se tocan
  e.respondWith(
    fetch(e.request, { cache: 'no-store' }).then(r => { const c = r.clone(); caches.open(CACHE).then(ca => ca.put(e.request, c)); return r; })
      .catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('./index.html')))
  );
});
