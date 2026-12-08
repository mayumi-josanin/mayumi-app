const CACHE_NAME = "mayumi-customer-survey-v190";
// **index.html が実際に読み込む住所（?v= まで）と同じに書くこと。**（2026-12-06 直した）
// 以前は全部を1つの版（ASSET_VERSION）で書いていて、index.html の ?v= と食い違っていた。
// そのため app.js などが一度も端末に残らず、開くたびにネットから取り直していた
// （電波が弱いと、そのぶん開くのが遅れる）。
// 食い違いは `npm run check`（scripts/check-sw-assets.js）で見つける。
const APP_ASSETS = [
  "./",
  "./index.html",
  "./styles.css?v=20261206-01",
  "./app.js?v=20261208-04",
  "./manifest.webmanifest?v=20260928-01",
  "./icons/apple-touch-icon.png?v=20260928-01",
  "./icons/icon-192.png?v=20260928-01",
  "../default-surveys.js?v=20260928-01",
  "../shared/api.js?v=20261202-01",
  "../shared/photo-loader.js?v=20260928-01",
];
const APP_ASSET_URLS = new Set(APP_ASSETS.map((asset) => new URL(asset, self.location.href).toString()));

self.addEventListener("install", (event) => {
  event.waitUntil(caches.open(CACHE_NAME).then((cache) => cache.addAll(APP_ASSETS)));
  self.skipWaiting();
});

self.addEventListener("message", (event) => {
  if (event.data?.type === "SKIP_WAITING") {
    self.skipWaiting();
  }
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches
      .keys()
      .then((keys) =>
        Promise.all(keys.filter((key) => key !== CACHE_NAME).map((key) => caches.delete(key))),
      ),
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const url = new URL(event.request.url);
  if (event.request.method !== "GET" || url.pathname.includes("/api/")) return;
  if (url.pathname.endsWith("/shared/gas-config.js")) return;

  if (event.request.mode === "navigate") {
    event.respondWith(fetch(event.request).catch(() => caches.match("./index.html")));
    return;
  }

  if (url.origin !== self.location.origin) return;
  if (!APP_ASSET_URLS.has(url.toString())) return;

  event.respondWith(
    caches.match(event.request).then((cached) => {
      if (cached) return cached;
      return fetch(event.request)
        .then((response) => {
          if (!response || response.status !== 200 || response.type === "opaque") {
            return response;
          }
          const copy = response.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
          return response;
        })
        .catch(() => caches.match(event.request));
    }),
  );
});
