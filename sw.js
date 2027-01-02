const CACHE_NAME = 'expense-pwa-v110';
const NETWORK_TIMEOUT_MS = 6000;
const REVALIDATE_TIMEOUT_MS = 8000;
const APP_SHELL = [
  './',
  './index.html',
  './manifest.json',
  './icons/icon.svg',
  './icons/icon-192.png',
  './icons/icon-192-maskable.png',
  './icons/icon-512.png',
  './icons/icon-512-maskable.png',
  './icons/apple-touch-icon.png'
];

function fetchWithTimeout(request, timeoutMs = NETWORK_TIMEOUT_MS) {
  if (typeof AbortController !== 'function') {
    return fetch(request);
  }
  const controller = new AbortController();
  const timerId = setTimeout(() => controller.abort(), timeoutMs);
  return fetch(request, { signal: controller.signal }).finally(() => {
    clearTimeout(timerId);
  });
}

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) =>
        Promise.all(
          APP_SHELL.map((assetUrl) => {
            const req = new Request(assetUrl, { cache: 'reload' });
            return fetchWithTimeout(req, REVALIDATE_TIMEOUT_MS)
              .then((response) => {
                if (response && response.ok) {
                  return cache.put(assetUrl, response);
                }
                return null;
              })
              .catch(() => null);
          })
        )
      )
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) =>
        Promise.all(
          keys
            .filter((key) => key !== CACHE_NAME)
            .map((key) => caches.delete(key))
        )
      )
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const { request } = event;

  // Never intercept non-GET requests (e.g., GAS POST add/delete)
  if (request.method !== 'GET') {
    return;
  }

  const url = new URL(request.url);

  // Never cache Google Apps Script API responses or cross-origin API calls
  if (
    url.origin !== self.location.origin ||
    url.hostname.includes('script.google.com') ||
    url.hostname.includes('script.googleusercontent.com')
  ) {
    return;
  }

  const isNavigation = request.mode === 'navigate' || url.pathname.endsWith('.html');

  // Cache-First / Stale-While-Revalidate for navigation & all same-origin static assets:
  // Serves cached app shell immediately so PWA Splash Screen never stalls on slow networks,
  // while quietly revalidating in the background with a bounded timeout.
  event.respondWith(
    caches.match(request, { ignoreSearch: isNavigation }).then((matched) => {
      const lookupFallback = matched
        ? Promise.resolve(matched)
        : (isNavigation ? caches.match('./index.html') : Promise.resolve(undefined));

      return lookupFallback.then((cached) => {
        const revalidatePromise = fetchWithTimeout(
          request,
          cached ? REVALIDATE_TIMEOUT_MS : NETWORK_TIMEOUT_MS
        )
          .then((response) => {
            if (response && response.ok) {
              const copy = response.clone();
              const navCopy = isNavigation ? response.clone() : null;
              caches.open(CACHE_NAME).then((cache) => {
                cache.put(request, copy).catch(() => null);
                if (navCopy) {
                  cache.put('./index.html', navCopy).catch(() => null);
                }
              }).catch(() => null);
            }
            return response;
          })
          .catch(() => cached);

        if (cached) {
          event.waitUntil(revalidatePromise.catch(() => null));
          return cached;
        }
        return revalidatePromise;
      });
    })
  );
});
