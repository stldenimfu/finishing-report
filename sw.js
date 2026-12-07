// Production Reports – offline shell. Always tries the network first so updates arrive at once;
// falls back to the saved copy only when there is no connection. Data (Firebase) is never cached here.
const CACHE = "prodrep-v2";
const SHELL = ["./", "index.html", "style.css", "app.js", "book.js", "core.js", "depts.js", "config.js", "manifest.webmanifest", "img/icons/icon-192.png"];
self.addEventListener("install", (e) => { e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL)).catch(() => {})); self.skipWaiting(); });
self.addEventListener("activate", (e) => { e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k))))); self.clients.claim(); });
self.addEventListener("fetch", (e) => {
  const u = new URL(e.request.url);
  if (e.request.method !== "GET" || u.origin !== location.origin) return;
  e.respondWith(fetch(e.request).then((r) => { if (r.ok && !/\.mp4$/.test(u.pathname)) { const c = r.clone(); caches.open(CACHE).then((x) => x.put(e.request, c)); } return r; }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
