const cachePrefix = 'lightoffice-offline-';
const cacheName = cachePrefix + '__BUILD_ID__';
const urls = __OFFLINE_FILES__.map(path => new URL(path, self.registration.scope).href);
const marker = new URL('__offline_ready__', self.registration.scope).href;
let preparation;

async function isReady() {
  if (!await caches.has(cacheName)) return false;
  const cache = await caches.open(cacheName);
  return Boolean(await cache.match(marker));
}

async function prepare() {
  if (await isReady()) return;
  const cache = await caches.open(cacheName);
  try {
    for (let offset = 0; offset < urls.length; offset += 12) {
      await cache.addAll(urls.slice(offset, offset + 12).map(url => new Request(url, { cache: 'reload' })));
    }
    const keys = new Set((await cache.keys()).map(request => request.url));
    if (urls.some(url => !keys.has(url))) throw new Error('Some editor assets are missing.');
    await cache.put(marker, new Response('ready'));
  } catch (error) {
    await caches.delete(cacheName);
    throw error;
  }
}

self.addEventListener('install', event => {
  event.waitUntil((async () => {
    const installed = (await caches.keys()).filter(name => name !== cacheName && name.startsWith(cachePrefix));
    for (const name of installed) {
      if (await (await caches.open(name)).match(marker)) { await prepare(); break; }
    }
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', event => {
  event.waitUntil((async () => {
    if (await isReady()) {
      for (const name of await caches.keys()) {
        if (name !== cacheName && name.startsWith(cachePrefix)) await caches.delete(name);
      }
    }
    await self.clients.claim();
  })());
});

self.addEventListener('message', event => {
  const port = event.ports[0];
  const action = event.data?.action;
  if (!port || !['status', 'prepare'].includes(action)) return;
  event.waitUntil((async () => {
    try {
      if (action === 'prepare') {
        preparation ??= prepare().finally(() => { preparation = undefined; });
        await preparation;
      }
      port.postMessage({ ready: await isReady() });
    } catch (error) {
      port.postMessage({ error: error.message });
    }
  })());
});

self.addEventListener('fetch', event => {
  const { request } = event;
  const url = new URL(request.url);
  if (request.method !== 'GET' || !url.href.startsWith(self.registration.scope) || request.headers.has('range')) return;
  const path = url.pathname;
  if (path.endsWith('/')) url.pathname += 'index.html';
  url.search = '';
  if (!urls.includes(url.href)) return;
  event.respondWith((async () => {
    if (await isReady()) {
      const match = await (await caches.open(cacheName)).match(url.href);
      if (match) return match;
    }
    return fetch(request);
  })());
});
