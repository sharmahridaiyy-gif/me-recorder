/* Keeps the app on the phone, so it opens with no signal. Change V whenever a file changes. */
const V = 'me-6', FILES = ['./', 'index.html', 'config.js', 'manifest.webmanifest', 'lexend.woff2', 'icon-192.png', 'icon-512.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(V).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x.startsWith('me-') && x !== V).map(x => caches.delete(x)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // answers go straight to Google, never through here
  if (u.pathname.endsWith('/config.js')) { // the newest link when online, the kept one when not
    const slow = new Promise((ok, no) => setTimeout(no, 2500)); // weak signal must not hold the app up
    e.respondWith(Promise.race([fetch(e.request), slow]).then(r => { if (r.ok) { const c = r.clone(); caches.open(V).then(x => x.put('config.js', c)); } return r; }).catch(() => caches.match('config.js')));
    return;
  }
  const page = u.pathname.replace(new URL(self.registration.scope).pathname, '');
  if (e.request.mode === 'navigate' && page && page !== 'index.html') return; // other pages, like setup.html, need internet
  e.respondWith(caches.match(e.request.mode === 'navigate' ? 'index.html' : e.request, { ignoreSearch: true }).then(r => r || fetch(e.request)));
});
