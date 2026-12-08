const CACHE_NAME = 'ggp-form-mandor-md2-v7';
const ASSETS = [
  './',
  './index.html',
  './distribusi.html',
  './destructive.html',
  './potensi-bonggol.html',
  './manifest.json'
];

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME).then(cache => cache.addAll(ASSETS))
  );
  self.skipWaiting();
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys().then(keys =>
      Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', event => {
  if (event.request.method !== 'GET') return;

  const url = new URL(event.request.url);
  if (url.origin !== self.location.origin) return;

  // 1. Halaman HTML (navigate): Network-First agar update dari GitHub langsung tampil saat ada sinyal,
  //    dan otomatis ambil dari cache (anti-dino) saat HP sedang offline.
  if (event.request.mode === 'navigate') {
    event.respondWith(
      fetch(event.request)
        .then(networkRes => {
          if (networkRes && networkRes.ok) {
            const clone = networkRes.clone();
            caches.open(CACHE_NAME).then(cache => cache.put(event.request, clone));
          }
          return networkRes;
        })
        .catch(() =>
          caches.match(event.request, { ignoreSearch: true }).then(cached => cached || caches.match('./index.html'))
        )
    );
    return;
  }

  // 2. File pendukung lainnya (manifest, ikon, dll.)
  event.respondWith(
    caches.match(event.request, { ignoreSearch: true }).then(cachedRes => {
      return cachedRes || fetch(event.request).then(networkRes => {
        if (networkRes && networkRes.ok) {
          const clone = networkRes.clone();
          caches.open(CACHE_NAME).then(cache => cache.put(event.request, clone));
        }
        return networkRes;
      });
    })
  );
});
