// Bump VERSION on every release so phones pick up the new app.
const VERSION = 'v1.1.0';
// Caches are shared across the whole web address, so only ever touch our own.
const PREFIX = 'hc-checkin-';
const CACHE = PREFIX + VERSION;
const SHELL = ['./', 'index.html', 'app.css', 'app.js', 'config.js', 'fields.js', 'sheet.js', 'data.js',
  'vendor/msal-browser.min.js', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/apple-touch-icon.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL.map((u) => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((keys) => Promise.all(keys.filter((k) => k.startsWith(PREFIX) && k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return; // never cache Graph or sign-in
  e.respondWith(
    caches.match(e.request, { ignoreSearch: true }).then((hit) => hit || fetch(e.request))
  );
});
