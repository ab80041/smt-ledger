/* SMT Ledger phone app: keeps the app's own files on the phone so it opens with no internet.
   Online it always loads the newest version; offline it uses the copy on the phone. */
const V = 'smt-ledger-2aea77bce1', FILES = ["./", "index.html", "code.js", "mock.js", "engine.js", "manifest.webmanifest", "icon-192.png", "icon-512.png", "apple-touch-icon.png"];
self.addEventListener('install', e => { e.waitUntil(caches.open(V).then(c => Promise.all(FILES.map(f => fetch(f, { cache: 'reload' }).then(r => { if (!r.ok) throw new Error(f); return c.put(f, r); })))).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== V).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
/* online: always the newest files from the internet, so an update shows at once. Offline or very slow: the copy on the phone. */
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;   // the ledger server is never cached
  const key = e.request.mode === 'navigate' ? 'index.html' : e.request;
  e.respondWith(new Promise(done => {
    let over = false;
    const fromCache = () => caches.match(key, { ignoreSearch: true }).then(hit => hit || caches.match('./'));
    const t = setTimeout(() => fromCache().then(hit => { if (hit && !over) { over = true; done(hit); } }), 4000);
    fetch(e.request, { cache: 'no-cache' }).then(r => {
      if (r.ok) { const copy = r.clone(); caches.open(V).then(c => c.put(key, copy)); }
      if (!over) { over = true; clearTimeout(t); done(r); }
    }).catch(() => fromCache().then(hit => { if (!over) { over = true; clearTimeout(t); done(hit || Response.error()); } }));
  }));
});
