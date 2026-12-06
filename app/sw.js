/* ============================================================
   Portefolio — Service Worker 100 % Hors Ligne (Android PWA)
   - Pré-cache complet de l'application, de SheetJS et des packs de langues
   - Stratégie Cache-First + mise à jour silencieuse en arrière-plan
   ============================================================ */

const CACHE_NAME = "portefolio-cache-v1";

const PRECACHE_ASSETS = [
  "./",
  "./index.html",
  "./manifest.webmanifest",
  "./css/styles.css",
  "./assets/logo.jpg",
  "./icons/icon-192.png",
  "./icons/icon-512.png",
  "./icons/icon-maskable-512.png",
  "./vendor/xlsx.full.min.js",
  "./js/i18n.js",
  "./js/auth.js",
  "./js/calculator.js",
  "./js/db.js",
  "./js/excel-io.js",
  "./js/app.js",
  "./locales/es.json",
  "./locales/de.json",
  "./locales/pt.json",
  "./locales/tr.json"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(PRECACHE_ASSETS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  event.respondWith(
    caches.match(req).then((cached) => {
      const networkFetch = fetch(req)
        .then((res) => {
          if (res && res.status === 200 && res.type === "basic") {
            const copy = res.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(req, copy));
          }
          return res;
        })
        .catch(() => cached);

      return cached || networkFetch;
    })
  );
});
