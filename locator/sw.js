// Keeps the app on the handheld. Uses the newest copy on wifi and the stored copy when wifi drops.
const C = 'locator', FILES = ['./', 'logic.js', 'qrcode.js', 'jsqr.js', 'manifest.webmanifest', 'icon.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(C).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || !u.href.startsWith(self.registration.scope)) return;
  const key = e.request.mode === 'navigate' ? './' : u.href;
  e.respondWith((async () => {
    const c = await caches.open(C);
    try { const r = await fetch(e.request, { cache: 'no-cache', signal: AbortSignal.timeout(4000) }); if (r.ok) { await c.put(key, r.clone()); return r; } } catch {}
    return (await c.match(key)) || Response.error();
  })());
});
