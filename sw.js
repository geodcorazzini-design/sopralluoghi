/* Service worker: con la rete prende sempre i file aggiornati, senza rete usa la copia salvata */
const CACHE = "sopralluoghi-v1.2.1";
const ASSETS = ["./", "./index.html", "./app.css", "./app.js", "./lib/core.js", "./lib/docx-fill.js", "./lib/drive.js",
  "./vendor/jszip.min.js", "./vendor/xlsx.full.min.js", "./manifest.webmanifest", "./icons/icon-192.png", "./icons/icon-512.png"];
self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS.map(u => new Request(u, { cache: "reload" })))).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  if (e.request.method !== "GET" || u.origin !== location.origin) return; // Google e Drive vanno sempre in rete
  e.respondWith((async () => {
    const cache = await caches.open(CACHE);
    try {
      const ctrl = new AbortController(); const t = setTimeout(() => ctrl.abort(), 5000);
      const r = await fetch(e.request, { cache: "no-cache", signal: ctrl.signal });
      clearTimeout(t);
      if (r.ok) cache.put(e.request, r.clone());
      return r;
    } catch (err) {
      const hit = await caches.match(e.request, { ignoreSearch: true });
      return hit || Response.error();
    }
  })());
});
