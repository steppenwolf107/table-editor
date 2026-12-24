// Offline support. The cached copy starts at once and is refreshed in the background,
// so a new version appears on the next start. Raise VERSION when the file list changes.
const PREFIX = 'table-editor-';
const VERSION = PREFIX + 'v1';
const FILES = ['./', 'index.html', 'manifest.webmanifest', 'icons/icon.svg', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-maskable-512.png', 'icons/apple-touch-icon.png'];

self.addEventListener('install', event => {
  event.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});

// Other apps on the same github.io address share this storage, so only own caches are removed.
self.addEventListener('activate', event => {
  event.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k.startsWith(PREFIX) && k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  event.respondWith((async () => {
    const cache = await caches.open(VERSION);
    const cached = await cache.match(req, { ignoreSearch: true });
    const fresh = fetch(req, { cache: 'no-cache' }).then(async res => { if (res.ok) await cache.put(req, res.clone()); return res; });
    if (cached) { event.waitUntil(fresh.catch(() => {})); return cached; }
    return fresh.catch(async () => (req.mode === 'navigate' && await cache.match('index.html')) || Response.error());
  })());
});
