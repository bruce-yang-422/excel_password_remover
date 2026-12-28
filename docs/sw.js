/**
 * Versioned offline-first Service Worker for Excel Password Remover PWA.
 * All asset URLs resolve relative to self.registration.scope for GitHub Pages subpath support.
 */

const CACHE_VERSION = 'v1.0.26';
const CACHE_NAME = `excel-password-remover-${CACHE_VERSION}`;

const PRECACHE_ASSETS = [
  './',
  './index.html',
  './manifest.webmanifest',
  './assets/logo.svg',
  './assets/icon-192.png',
  './assets/icon-512.png',
  './assets/icon-maskable-512.png',
  './templates/password-book-zh-TW.csv',
  './templates/password-book-zh-TW.xlsx',
  './templates/password-book-en.csv',
  './templates/password-book-en.xlsx',
  './src/ui/styles.css',
  './src/ui/app.js',
  './src/ui/password-settings.js',
  './src/ui/pwa.js',
  './src/report-worker.js',
  './src/settings/index.js',
  './src/settings/schema.js',
  './src/settings/book-entries.js',
  './src/settings/csv.js',
  './src/settings/table.js',
  './src/settings/xlsx.js',
  './src/settings/password-book-store.js',
  './src/core/index.js',
  './src/core/cfbf.js',
  './src/core/crypto.js',
  './src/core/excel-decrypt.js',
  './src/core/inflate.js',
  './src/core/naming.js',
  './src/core/platforms.js',
  './src/core/processor.js',
  './src/core/xls.js',
  './src/core/xls-to-xlsx.js',
  './src/core/zip.js',
  './src/vendor/sheetjs/xlsx.mjs',
  './src/vendor/sheetjs/cpexcel.full.mjs',
];

function resolveAssetUrls() {
  const base = self.registration.scope;
  return PRECACHE_ASSETS.map((path) => new URL(path, base).href);
}

self.addEventListener('install', (event) => {
  event.waitUntil(
    (async () => {
      const cache = await caches.open(CACHE_NAME);
      const urls = resolveAssetUrls();
      await Promise.all(
        urls.map(async (url) => {
          const response = await fetch(new Request(url, { cache: 'reload' }));
          if (!response.ok) {
            throw new Error(`無法快取資源：${url} (${response.status})`);
          }
          await cache.put(url, response);
        })
      );
    })()
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    (async () => {
      const keys = await caches.keys();
      await Promise.all(
        keys
          .filter((key) => key.startsWith('excel-password-remover-') && key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      );
      await self.clients.claim();
    })()
  );
});

self.addEventListener('message', (event) => {
  const data = event.data;
  if (!data || typeof data !== 'object') return;

  if (data.type === 'SKIP_WAITING') {
    event.waitUntil(self.skipWaiting());
    return;
  }

  if (data.type === 'CHECK_CACHE_READY' && event.ports && event.ports[0]) {
    const port = event.ports[0];
    event.waitUntil(
      (async () => {
        try {
          const hasCache = await caches.has(CACHE_NAME);
          if (!hasCache) {
            port.postMessage({ ready: false, version: CACHE_VERSION });
            return;
          }
          const cache = await caches.open(CACHE_NAME);
          const urls = resolveAssetUrls();
          const matches = await Promise.all(urls.map((url) => cache.match(url)));
          const allCached = matches.every(Boolean);
          port.postMessage({ ready: allCached, version: CACHE_VERSION });
        } catch {
          port.postMessage({ ready: false, version: CACHE_VERSION });
        }
      })()
    );
  }
});

self.addEventListener('fetch', (event) => {
  const { request } = event;
  if (request.method !== 'GET') return;

  const url = new URL(request.url);
  if (url.origin !== self.location.origin) return;
  if (!url.href.startsWith(self.registration.scope)) return;

  event.respondWith(
    (async () => {
      const cache = await caches.open(CACHE_NAME);

      if (request.mode === 'navigate') {
        const indexUrl = new URL('./index.html', self.registration.scope).href;
        const cachedIndex = (await cache.match(request)) || (await cache.match(indexUrl));
        if (cachedIndex) return cachedIndex;
        return fetch(request);
      }

      const cached = await cache.match(request, { ignoreSearch: true });
      if (cached) return cached;

      const networkResp = await fetch(request);
      return networkResp;
    })()
  );
});
