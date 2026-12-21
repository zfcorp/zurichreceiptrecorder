const CACHE_NAME = "receipt-recorder-shell-v15";
const APP_SHELL = ["/index.html", "/styles.css?v=assignments-1", "/transfer.js?v=assignments-1",
  "/app.js?v=assignments-1", "/manifest.webmanifest", "/icon.svg"];

self.addEventListener("install", event => {
  event.waitUntil(caches.open(CACHE_NAME).then(cache =>
    cache.addAll(APP_SHELL.map(url => new Request(url, { cache:"reload", credentials:"omit" })))));
  // Wait for existing tabs (including in-progress uploads) to close before activating.
});

self.addEventListener("activate", event => {
  event.waitUntil((async () => {
    for (const name of await caches.keys()) {
      if (name.startsWith("receipt-recorder-shell-") && name !== CACHE_NAME) await caches.delete(name);
    }
    await self.clients.claim();
  })());
});

self.addEventListener("fetch", event => {
  const url = new URL(event.request.url);
  if (event.request.method !== "GET" || url.origin !== self.location.origin) return;
  const asset = url.pathname === "/" || url.pathname === "/index.html" ? "/index.html" : url.pathname + url.search;
  if (!APP_SHELL.includes(asset)) return;
  event.respondWith(caches.open(CACHE_NAME).then(async cache => (await cache.match(asset)) || fetch(event.request)));
});
