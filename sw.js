// offline cache for the hosted copy — after one visit the tool works
// with no network at all, same as the downloaded compare.html.
// NETWORK-FIRST: deploys reach returning users immediately; the cache
// is only the offline fallback. Bump CACHE on any sw.js change so the
// old cache is deleted on activate.
const CACHE = "tc-v2";
const ASSETS = ["./", "index.html", "compare.html", "app.js", "engine.js", "manifest.webmanifest", "icon.svg"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE)
    .then(c => c.addAll(ASSETS))
    .catch(() => {})               // offline first-visit still installs
    .then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(
    caches.keys()
      .then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  if (e.request.method !== "GET") return;
  e.respondWith(
    fetch(e.request)
      .then(res => {
        const copy = res.clone();
        caches.open(CACHE).then(c => c.put(e.request, copy));
        return res;
      })
      .catch(() => caches.match(e.request)));
});
