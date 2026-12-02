// Caches the installable shell so the app opens offline. The scheduling app itself
// loads from Apps Script inside the frame and always needs a connection.
const CACHE = 'common-hours-v2';
const SHELL = ['./', 'index.html', 'notify.js', 'manifest.webmanifest', 'icons/icon.svg', 'icons/icon-32.png',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-maskable-512.png', 'icons/apple-touch-icon.png'];

self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE).then(cache => cache.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', event => {
  event.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(key => key !== CACHE).map(key => caches.delete(key))))
    .then(() => self.clients.claim()));
});

// Tapping a notification focuses the open app, or opens it.
self.addEventListener('notificationclick', event => {
  event.notification.close();
  const scope = self.registration.scope;
  event.waitUntil(self.clients.matchAll({type: 'window', includeUncontrolled: true}).then(list => {
    const open = list.find(client => client.url.startsWith(scope));
    return open ? open.focus() : self.clients.openWindow(scope);
  }));
});

// Network first, so a new version of the shell shows up on the next visit.
self.addEventListener('fetch', event => {
  const url = new URL(event.request.url);
  if (event.request.method !== 'GET' || url.origin !== location.origin) return;
  event.respondWith(fetch(event.request).then(response => {
    if (response.ok) {
      const copy = response.clone();
      caches.open(CACHE).then(cache => cache.put(event.request, copy));
    }
    return response;
  }).catch(() => caches.match(event.request).then(hit => hit || caches.match('./'))));
});
