// Service worker de « La gestion de projet démystifiée »
// - Hors ligne : tous les fichiers de la version sont gardés sur l'appareil.
// - Mises à jour façon App Store : la nouvelle version se télécharge en arrière-plan,
//   puis s'installe quand on appuie sur « Mettre à jour » dans l'application.
const VERSION = 'gpd-1.2.0';
const FILES = ['./', 'index.html', 'manifest.webmanifest',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-maskable-512.png', 'icons/apple-touch-icon.png', 'icons/favicon-32.png',
  'fonts/schibsted-400.woff2', 'fonts/schibsted-500.woff2', 'fonts/schibsted-600.woff2', 'fonts/schibsted-800.woff2'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION)
    .then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' }))))
    .then(() => { if (!self.registration.active) return self.skipWaiting(); })); // 1re installation : actif tout de suite
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(ks => Promise.all(ks.filter(k => k.startsWith('gpd-') && k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('message', e => { if (e.data === 'skip') self.skipWaiting(); }); // bouton « Mettre à jour »
self.addEventListener('fetch', e => {
  const r = e.request, u = new URL(r.url);
  if (r.method !== 'GET' || u.origin !== location.origin || u.pathname.endsWith('/version.json')) return;
  e.respondWith(caches.open(VERSION).then(c => c.match(r, { ignoreSearch: true }).then(hit => hit ||
    fetch(r).then(res => { if (res.ok) c.put(r, res.clone()); return res; })
      .catch(() => r.mode === 'navigate' ? c.match('index.html') : Response.error()))));
});
