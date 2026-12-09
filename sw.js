const CACHE = "olx-excel-v1";
const FILES = ["./", "./index.html", "./manifest.json"];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES)));
});

self.addEventListener("fetch", (e) => {
  if (e.request.url.includes("workers.dev")) return;
  e.respondWith(caches.match(e.request).then((r) => r || fetch(e.request)));
});
