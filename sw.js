const CACHE_NAME = "sany-warehouse-shell-v53";
const APP_ROOT = self.registration.scope;
const APP_SHELL = [
  APP_ROOT,
  new URL("manifest.webmanifest", APP_ROOT).href,
  new URL("icons/sany-app.svg?v=4", APP_ROOT).href,
  new URL("assets/hero-excavator.jpg", APP_ROOT).href,
  new URL("assets/hero-haul-truck.jpg", APP_ROOT).href,
  new URL("assets/hero-crane.jpg", APP_ROOT).href,
  new URL("assets/hero-concrete-pump.jpg", APP_ROOT).href,
  new URL("assets/hero-mining-truck.jpg", APP_ROOT).href,
  new URL("assets/hero-wheel-loader.jpg", APP_ROOT).href,
  new URL("assets/hero-container-handler.jpg", APP_ROOT).href,
  new URL("assets/hero-motor-grader.jpg", APP_ROOT).href,
  new URL("assets/hero-excavator-alt.jpg", APP_ROOT).href
];

self.addEventListener("install", event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE_NAME);
    await cache.addAll(APP_SHELL);
    await self.skipWaiting();
  })());
});

self.addEventListener("activate", event => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(key => key !== CACHE_NAME).map(key => caches.delete(key)));
    await self.clients.claim();
  })());
});

self.addEventListener("fetch", event => {
  const request = event.request;
  const url = new URL(request.url);
  if (request.method !== "GET" || url.origin !== self.location.origin) return;

  if (request.mode === "navigate") {
    event.respondWith((async () => {
      try {
        const response = await fetch(request);
        if (response.ok) {
          const cache = await caches.open(CACHE_NAME);
          await cache.put(APP_ROOT, response.clone());
        }
        return response;
      } catch (error) {
        return (await caches.match(request)) || (await caches.match(APP_ROOT)) ||
          new Response("Halaman aplikasi belum tersedia offline. Sambungkan internet lalu buka kembali.", {
            status: 503,
            headers: { "Content-Type": "text/plain; charset=utf-8" }
          });
      }
    })());
    return;
  }

  if (APP_SHELL.includes(request.url)) {
    event.respondWith((async () => {
      const cached = await caches.match(request);
      if (cached) return cached;
      const response = await fetch(request);
      if (response.ok) {
        const cache = await caches.open(CACHE_NAME);
        await cache.put(request, response.clone());
      }
      return response;
    })());
  }
});
