/* AI Excel Studio service worker.
   Caches ONLY static app assets so the installed PWA opens fast/offline.
   API calls (/api/, /health) and user files/data are NEVER cached. */
const CACHE = "ai-excel-studio-static-v3";
const STATIC_ASSETS = [
  "/manifest.webmanifest",
  "/logo.svg",
  "/icon-192.png",
  "/icon-512.png",
  "/icon-maskable-512.png",
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE).then((cache) => cache.addAll(STATIC_ASSETS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const url = new URL(event.request.url);
  if (event.request.method !== "GET") return;
  // Engine API and health checks always go to the network, uncached.
  if (url.pathname.startsWith("/api/") || url.pathname === "/health") return;
  const isStatic = url.pathname.startsWith("/_next/static/")
    || STATIC_ASSETS.includes(url.pathname);
  if (isStatic) {
    event.respondWith(
      caches.match(event.request).then((hit) => hit || fetch(event.request)
        .then((res) => {
          const copy = res.clone();
          caches.open(CACHE).then((cache) => cache.put(event.request, copy));
          return res;
        }))
    );
    return;
  }
  if (event.request.mode === "navigate") {
    // Network-first for pages; cached shell only as an offline fallback.
    event.respondWith(
      fetch(event.request)
        .then((res) => {
          const copy = res.clone();
          caches.open(CACHE).then((cache) => cache.put("/", copy));
          return res;
        })
        .catch(() => caches.match("/"))
    );
  }
});
