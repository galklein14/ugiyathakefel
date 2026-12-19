// עוגיית הכפל – עבודה בלי אינטרנט
const CACHE = 'kefel-v27';
const CORE = ['/', '/index.html', '/giborim/', '/privacy.html', '/manifest.webmanifest', '/favicon.png',
  '/icons/icon-192.png', '/icons/icon-512.png', '/icons/apple-touch-icon.png',
  '/fonts/rubik-hebrew-400-normal.woff2', '/fonts/rubik-hebrew-600-normal.woff2', '/fonts/rubik-hebrew-800-normal.woff2',
  '/fonts/rubik-latin-400-normal.woff2', '/fonts/rubik-latin-600-normal.woff2', '/fonts/rubik-latin-800-normal.woff2', '/music/intro.m4a', '/music/ding.m4a'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  // the page itself: network first, so updates arrive; fall back to the saved copy offline
  if (req.mode === 'navigate') {
    const path = new URL(req.url).pathname, key = path.startsWith('/giborim') ? '/giborim/' : (path === '/' || path === '/index.html') ? '/' : path;
    e.respondWith(fetch(req).then(r => { if (r.ok) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(key, copy)); } return r; })
      .catch(() => caches.match(key).then(r => r || caches.match('/'))));
    return;
  }
  // fonts, icons and other files: saved copy first, refreshed in the background
  e.respondWith(caches.match(req).then(hit => {
    const net = fetch(req).then(r => { if (r.ok) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(req, copy)); } return r; }).catch(() => hit);
    return hit || net;
  }));
});
