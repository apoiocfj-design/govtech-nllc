/**
 * SERVICE WORKER - GOVTECH NLLC PWA (v3.0 — Network-First para HTML)
 * Garante atualizações imediatas após cada deploy sem prender o usuário em cache antigo,
 * mantendo fallback offline para ativos estáticos essenciais.
 */

const CACHE_NAME = "govtech-nllc-v3.0";
const OFFLINE_ASSETS = [
  "/manifest.json",
  "/favicon.ico",
  "/icon_transparent_96.png",
  "/brasao_oficial.png"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) =>
      cache.addAll(OFFLINE_ASSETS).catch(() => {})
    )
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys.map((key) => (key !== CACHE_NAME ? caches.delete(key) : null))
      )
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;
  if (req.url.includes("/api/") || req.url.includes("onrender.com") || req.url.includes("googleapis.com") || req.url.includes("firebase")) {
    return;
  }

  // Network-First para páginas HTML (sempre entrega a versão mais recente publicada)
  const isNavOrHtml = req.mode === "navigate" || req.url.endsWith("/") || req.url.includes(".html");
  if (isNavOrHtml) {
    event.respondWith(
      fetch(req)
        .then((resp) => {
          if (resp && resp.ok) {
            const clone = resp.clone();
            caches.open(CACHE_NAME).then((c) => c.put(req, clone)).catch(() => {});
          }
          return resp;
        })
        .catch(() => caches.match(req).then((r) => r || caches.match("/index.html")))
    );
    return;
  }

  // Cache-First apenas para imagens/ícones estáticos
  event.respondWith(
    caches.match(req).then((cached) => cached || fetch(req))
  );
});
