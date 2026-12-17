const IMAGE_CACHE_NAME = 'wuhuo-catalog-images-v1';

self.addEventListener('install', (event) => {
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((key) => key !== IMAGE_CACHE_NAME)
          .map((key) => caches.delete(key))
      )
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  // Strictly cache repository images only; never cache HTML, JS, or live stock JSON
  const isCatalogImage =
    url.pathname.includes('/images/') &&
    /\.(webp|png|jpe?g)$/i.test(url.pathname);
  if (!isCatalogImage) return;

  event.respondWith(
    caches.open(IMAGE_CACHE_NAME).then((cache) =>
      cache.match(req).then((cachedResponse) => {
        if (cachedResponse) {
          return cachedResponse;
        }
        return fetch(req).then((networkResponse) => {
          if (networkResponse && networkResponse.ok && networkResponse.type === 'basic') {
            cache.put(req, networkResponse.clone());
          }
          return networkResponse;
        });
      })
    )
  );
});
