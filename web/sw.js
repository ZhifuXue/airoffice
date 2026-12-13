const CACHE_NAME = "plume-studio-v1.0.0";
const CORE_ASSETS = [
  "./",
  "./index.html",
  "./manifest.webmanifest",
  "./assets/icon.svg",
  "./styles/tokens.css",
  "./styles/layout.css",
  "./styles/studios.css",
  "./js/app.js",
  "./js/core/codecs.js",
  "./js/core/formats.js",
  "./js/core/vault.js",
  "./js/templates/gallery.js",
  "./js/modules/word.js",
  "./js/modules/excel.js",
  "./js/modules/ppt.js",
  "./js/modules/pdf.js"
];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE_NAME).then(c => c.addAll(CORE_ASSETS)));
  self.skipWaiting();
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k))))
  );
  self.clients.claim();
});

self.addEventListener("fetch", (e) => {
  e.respondWith(caches.match(e.request).then(cached => cached || fetch(e.request)));
});
