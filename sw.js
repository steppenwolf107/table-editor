// Offline support for the Table Editor. The page itself comes from the network when it answers within three seconds,
// so a new version shows up at the next start. Without a connection the stored copy opens.
// Raise VERSION when the file list changes.
const PREFIX = 'table-editor-';
const VERSION = PREFIX + 'v3';
const FILES = ['./', 'manifest.webmanifest', 'icons/icon.svg', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-maskable-512.png', 'icons/apple-touch-icon.png'];

const scope = self.registration.scope;
const keyOf = u => { const x = new URL(u); return x.origin + x.pathname.replace(/index\.html$/, ''); };

self.addEventListener('install', event => {
  event.waitUntil(caches.open(VERSION)
    .then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'no-cache' }))))
    .then(() => self.skipWaiting()));
});

// Other apps on the same github.io address share this storage, so only own caches are removed.
self.addEventListener('activate', event => {
  event.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k.startsWith(PREFIX) && k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

// Stores the complete answer, so a connection that breaks off halfway never leaves half a page behind.
async function load(cache, key, url) {
  const res = await fetch(url, { cache: 'no-cache', credentials: 'same-origin' });
  if (!res.ok || res.redirected) return res;
  // The body is already unpacked here, so its old length and encoding no longer apply
  const headers = new Headers(res.headers); headers.delete('content-encoding'); headers.delete('content-length');
  const body = await res.blob(), copy = () => new Response(body, { status: 200, headers });
  await cache.put(key, copy()).catch(() => {});
  return copy();
}

self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET' || !req.url.startsWith(scope)) return;
  event.respondWith((async () => {
    const cache = await caches.open(VERSION), key = keyOf(req.url), page = req.mode === 'navigate';
    const stored = await cache.match(key), fresh = load(cache, key, req.url);
    event.waitUntil(fresh.catch(() => {}));
    if (!stored) return fresh.catch(async () => (page && await cache.match(scope)) || Response.error());
    if (!page) return stored;
    const wait = new Promise(r => setTimeout(r, 3000, stored));
    return Promise.race([fresh.then(r => r.ok ? r : stored, () => stored), wait]);
  })());
});
