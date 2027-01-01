// Opens the page without a connection. Always tries the network first, so updates show right away.
const NAME = 'home-tracker-24', FILES = ['./', 'manifest.webmanifest', 'icon.svg', 'icon-192.png'];
self.addEventListener('install', e => { self.skipWaiting(); e.waitUntil(caches.open(NAME).then(c => c.addAll(FILES))); });
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== NAME && !['shared', 'cfg'].includes(n)).map(n => caches.delete(n)))).then(() => self.clients.claim())));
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

// A push carries no words. This asks the Google Sheet what to say, then shows it.
self.addEventListener('push', e => e.waitUntil((async () => {
  let note = null;
  try {
    const c = await (await (await caches.open('cfg')).match('cfg')).json();
    const r = await fetch(c.url, { method: 'POST', body: JSON.stringify({ a: 'note', id: c.id, key: c.key, pass: c.pass }) });
    note = (await r.json()).note;
  } catch (err) { /* offline: show the plain one */ }
  note = note || { title: 'Home Tracker', body: 'Tap to see what is left today.', url: './' };
  await self.registration.showNotification(note.title, { body: note.body, icon: 'icon-192.png', badge: 'badge.png', tag: 'home', renotify: true, data: { url: note.url } });
})()));
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = new URL(e.notification.data && e.notification.data.url || './', self.registration.scope).href;
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(async l => { if (l.length) { try { const w = await l[0].navigate(url); return w.focus(); } catch (err) { /* open a new one */ } } return self.clients.openWindow(url); }));
});
