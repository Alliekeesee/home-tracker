// Opens the page without a connection. Always tries the network first, so updates show right away.
const NAME = 'home-tracker-5', FILES = ['./', 'manifest.webmanifest', 'icon.svg', 'icon-192.png'];
self.addEventListener('install', e => { self.skipWaiting(); e.waitUntil(caches.open(NAME).then(c => c.addAll(FILES))); });
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== NAME && n !== 'shared').map(n => caches.delete(n)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method === 'POST' && u.origin === location.origin) { // a screenshot shared from another app
    e.respondWith((async () => {
      const files = (await e.request.formData()).getAll('shots').filter(f => f.size), c = await caches.open('shared');
      for (const k of await c.keys()) await c.delete(k);
      await Promise.all(files.map((f, i) => c.put('shared-' + i, new Response(f, { headers: { 'content-type': f.type } }))));
      return Response.redirect('./?log=shots', 303);
    })());
    return;
  }
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  const key = e.request.mode === 'navigate' ? './' : e.request;
  e.respondWith(fetch(e.request).then(r => { if (r.ok) { const copy = r.clone(); e.waitUntil(caches.open(NAME).then(c => c.put(key, copy))); } return r; }).catch(() => caches.match(key)));
});
