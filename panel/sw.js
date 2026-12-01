/* Hub Panel service worker (v4.37). Keeps only the panel's own files so it opens fast.
   Never stores load data: the Hub API (a POST to script.google.com) always goes to the network. */
const CACHE = 'fh-panel-4.37';
const FILES = ['./', 'index.html', 'panel.css', 'panel.js', 'manifest.webmanifest'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).catch(() => {})); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('fh-panel-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const req = e.request; const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return;   // the Hub API and everything else: network only
  e.respondWith(caches.open(CACHE).then(c => fetch(req).then(r => { if (r && r.ok) c.put(req, r.clone()); return r; }).catch(() => c.match(req, { ignoreSearch: true }))));
});
