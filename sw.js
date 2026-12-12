const CACHE_NAME = 'mayumi-app-v107';
// 同一オリジンに管理者アプリ (/admin/) の Service Worker も同居しているため、
// 後片付けはお客様アプリ自身のキャッシュだけに限定する。
const CACHE_PREFIX = 'mayumi-app-';
const ASSETS = [
  './',
  './index.html',
  './stamp-launch.html',
  './app.js',
  './lecture-survey.js',
  './lecture-survey.css',
  './omikuji.js',
  './omikuji.css',
  './style.css',
  // icon.png（4.7MB）は配らない。入れる方全員が読むことになっていた（2026-09-13）
  './icons/icon-180.png',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './logo-mayumi.png',
  './img/home-banner.jpg',
  './img/visit-stamp.png',
  './manifest.json'
];

function isHtmlRequest(request) {
  const accept = request.headers.get('accept') || '';
  return request.mode === 'navigate' || accept.includes('text/html');
}

function isNetworkFirstAsset(requestUrl) {
  const pathname = requestUrl.pathname || '';
  return pathname.endsWith('/index.html') ||
    pathname.endsWith('/app.js') ||
    pathname.endsWith('/style.css') ||
    pathname.endsWith('/manifest.json') ||
    pathname.endsWith('/stamp-launch.html');
}

function createNoStoreRequest(request) {
  try {
    return new Request(request, { cache: 'no-store' });
  } catch (e) {
    return request;
  }
}

async function networkFirst(request) {
  const cache = await caches.open(CACHE_NAME);
  try {
    const response = await fetch(createNoStoreRequest(request));
    cache.put(request, response.clone());
    return response;
  } catch (err) {
    const cached = await cache.match(request);
    if (cached) return cached;
    throw err;
  }
}

async function staleWhileRevalidate(request) {
  const cache = await caches.open(CACHE_NAME);
  const cached = await cache.match(request);
  const networkPromise = fetch(request).then((response) => {
    cache.put(request, response.clone());
    return response;
  }).catch(() => null);
  return cached || networkPromise || fetch(request);
}

self.addEventListener('push', (event) => {
  const data = event.data ? event.data.json() : { title: 'まゆみ助産院', body: '新しいお知らせがあります' };
  const targetPage = data && data.data && data.data.openPage ? String(data.data.openPage) : String(data.openPage || '');
  const targetUrl = data && data.url
    ? data.url
    : ('./index.html' + (targetPage ? ('?open=' + encodeURIComponent(targetPage)) : ''));
  const options = {
    body: data.body,
    icon: './icons/icon-192.png',
    badge: './icons/icon-192.png',
    vibrate: [200, 100, 200],
    data: {
      url: targetUrl,
      openPage: targetPage
    }
  };
  event.waitUntil(
    self.registration.showNotification(data.title, options)
  );
});

self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const targetUrl = event.notification && event.notification.data && event.notification.data.url
    ? event.notification.data.url
    : './index.html';
  event.waitUntil((async () => {
    const allClients = await clients.matchAll({ type: 'window', includeUncontrolled: true });
    if (allClients && allClients.length) {
      const client = allClients[0];
      if ('focus' in client) await client.focus();
      if ('navigate' in client) await client.navigate(targetUrl);
      return;
    }
    await clients.openWindow(targetUrl);
  })());
});

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      return cache.addAll(ASSETS);
    })
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(
      keys
        .filter((key) => key.startsWith(CACHE_PREFIX) && key !== CACHE_NAME)
        .map((key) => caches.delete(key))
    );
    await self.clients.claim();
  })());
});

self.addEventListener('message', (event) => {
  if (event.data && event.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;

  const requestUrl = new URL(event.request.url);
  // お礼ページ（thanks/。ログイン不要・アンケートの回答後の行き先）はアプリとは別のページ。
  // ここで受け持つと、画像や PDF を差し替えたときに古いものが出ることがあるので、手を出さない（2026-12-07）
  if (requestUrl.origin === self.location.origin && requestUrl.pathname.indexOf('/thanks/') !== -1) return;
  const isSameOrigin = requestUrl.origin === self.location.origin;
  if (isHtmlRequest(event.request) || (isSameOrigin && isNetworkFirstAsset(requestUrl))) {
    event.respondWith(networkFirst(event.request));
    return;
  }

  if (isSameOrigin) {
    event.respondWith(staleWhileRevalidate(event.request));
  }
});
