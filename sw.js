/* Service Worker - NEXUS PWA */
const CACHE_NAME = 'nexus-pwa-v33-1';
const APP_SHELL = [
  './',
  './index.html',
  './manifest.json',
  './nexus-icon.png',
  './nexus-icon-192.png',
  './nexus-icon-maskable-512.png',
  './nexus-icon-maskable-192.png'
];
const NAV_TIMEOUT_MS = 4000;

self.addEventListener('install', (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE_NAME);
    const results = await Promise.allSettled(
      APP_SHELL.map(async (url) => {
        const resp = await fetch(new Request(url, { cache: 'reload' }));
        if (!resp || !resp.ok) {
          throw new Error(`Precache failed for ${url}: ${resp ? resp.status : 'no response'}`);
        }
        await cache.put(url, resp);
        return url;
      })
    );
    const coreCached = results
      .filter((r) => r.status === 'fulfilled')
      .map((r) => r.value);
    if (coreCached.includes('./') && coreCached.includes('./index.html')) {
      await self.skipWaiting();
    }
  })());
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  const url = new URL(event.request.url);
  if (url.origin !== self.location.origin) return;

  const isNav = event.request.mode === 'navigate';
  const controller = isNav && typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timerId = controller ? setTimeout(() => controller.abort(), NAV_TIMEOUT_MS) : null;

  const networkPromise = (() => {
    const reqInit = isNav ? { cache: 'no-cache' } : {};
    if (controller) reqInit.signal = controller.signal;
    const networkReq = isNav ? new Request(event.request, reqInit) : event.request;
    return fetch(networkReq);
  })();

  event.respondWith(
    networkPromise
      .then((response) => {
        if (timerId) clearTimeout(timerId);
        if (response && response.ok) {
          const clone = response.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone)).catch(() => {});
        }
        return response;
      })
      .catch(async () => {
        if (timerId) clearTimeout(timerId);
        const cached = await caches.match(event.request);
        if (cached) return cached;
        if (isNav) {
          return (await caches.match('./index.html')) || (await caches.match('./')) || Response.error();
        }
        return Response.error();
      })
  );
});
