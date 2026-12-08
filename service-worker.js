const CACHE_NAME = 'ggp-form-mandor-md2-v6';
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

  // 1. Jika membuka halaman (dari ikon shortcut, klik menu, atau refresh)
  if (event.request.mode === 'navigate') {
    event.respondWith(
      caches.match(event.request, { ignoreSearch: true }).then(cachedPage => {
        if (cachedPage) {
          // Ambil dari cache instan (0 detik, anti-dino), sambil update di belakang layar jika ada sinyal
          fetch(event.request)
            .then(networkRes => {
              if (networkRes && networkRes.ok) {
                caches.open(CACHE_NAME).then(cache => cache.put(event.request, networkRes));
              }
            })
            .catch(() => {});
          return cachedPage;
        }
        // Jika belum ada di cache, coba jaringan atau arahkan ke index.html di cache
        return fetch(event.request).catch(() => caches.match('./index.html'));
      })
    );
    return;
  }

  // 2. Untuk file pendukung lainnya (manifest, ikon, dll.)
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
