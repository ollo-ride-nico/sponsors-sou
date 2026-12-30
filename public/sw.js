// Garde l'écran de l'appli disponible sans réseau. Les données, elles, viennent toujours du serveur.
const C = 'sponsors-v1';
self.addEventListener('install', e => { e.waitUntil(caches.open(C).then(c => c.add('/'))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== C).map(x => caches.delete(x))))); self.clients.claim(); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin || u.pathname !== '/') return;
  e.respondWith(fetch(e.request).then(r => {
    if (r.ok) { const cp = r.clone(); e.waitUntil(caches.open(C).then(c => c.put('/', cp))); }   // rangé sans la clé
    return r;
  }).catch(() => caches.match('/')));
});
