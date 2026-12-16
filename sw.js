/* Mostra la pàgina guardada al moment i la refresca en segon pla (a la següent obertura s'aplica la nova).
   Només guarda la pàgina principal del mateix domini; les crides al servidor (Apps Script) no es toquen. */
const CACHE = 'lpb-shell-v1';
self.addEventListener('install', e => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== self.location.origin) return;
  if (!(u.pathname === '/' || u.pathname.endsWith('/index.html'))) return;
  e.respondWith((async () => {
    const c = await caches.open(CACHE);
    const net = fetch(e.request).then(r => { if (r.ok) c.put('/', r.clone()); return r; }).catch(() => null);
    const hit = await c.match('/');
    if (hit) return hit;
    return (await net) || new Response('Sense connexió', { status: 503 });
  })());
});
