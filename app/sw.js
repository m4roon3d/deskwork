// Keeps the app working offline. Engine files have a hash in their name, so a kept copy never goes stale.
const SHELL = 'shell-{{build}}', ENGINES = 'engines';
const hashed = (u) => /\/engines\/.*-[0-9a-f]{12,}.*\.(wasm|js|ico)$/.test(u.pathname);
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => e.waitUntil((async () => {
  for (const k of await caches.keys()) if (k.startsWith('shell-') && k !== SHELL) await caches.delete(k);
  await self.clients.claim();
})()));
self.addEventListener('fetch', (e) => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin || !u.href.startsWith(self.registration.scope)) return;
  e.respondWith((async () => {
    const cache = await caches.open(hashed(u) ? ENGINES : SHELL), key = u.origin + u.pathname;
    if (hashed(u)) {
      const kept = await cache.match(key); if (kept) return kept;
      const r = await fetch(e.request);
      if (r.ok) { const dir = u.pathname.replace(/[^/]+$/, ''), kind = u.pathname.split('.').pop(); const c = r.clone(); e.waitUntil((async () => { for (const k of await cache.keys()) { const p = new URL(k.url).pathname; if (p.startsWith(dir) && p !== u.pathname && p.endsWith(kind) && p.split('/').length === u.pathname.split('/').length) await cache.delete(k); } await cache.put(key, c); })().catch(() => {})); }
      return r;
    }
    try { const r = await fetch(e.request); if (r.ok) { const c = r.clone(); e.waitUntil(cache.put(key, c).catch(() => {})); } return r; }
    catch (err) { const kept = await cache.match(key); if (kept) return kept; throw err; }
  })());
});
