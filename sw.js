// Guarda la aplicación en el móvil para que abra aunque no haya cobertura.
// Primero intenta la red (así los cambios se reciben al subirlos); si falla, usa la copia.
const CACHE = "gestiones-v1";
const BASE = [
  "./", "index.html", "app.js", "config.js", "manifest.webmanifest",
  "icon-192.png", "icon-512.png",
  "lib/msal-browser.min.js", "lib/sql-wasm.js", "lib/sql-wasm.wasm",
];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(BASE)).then(() => self.skipWaiting()));
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys()
      .then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (e) => {
  const r = e.request;
  if (r.method !== "GET" || new URL(r.url).origin !== location.origin) return;
  e.respondWith(
    fetch(r)
      .then((resp) => {
        if (resp.ok) {
          const copia = resp.clone();
          caches.open(CACHE).then((c) => c.put(r, copia));
        }
        return resp;
      })
      .catch(() => caches.match(r, { ignoreSearch: true }).then((m) => m || caches.match("index.html")))
  );
});
