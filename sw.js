const CACHE_NAME = "sapa-greged-v4-cache";
const ASSETS = [
  "./",
  "./index.html",
  "./ortu.html",
  "./guru.html",
  "./kepsek.html",
  "./admin.html",
  "./superadmin.html",
  "./config.js",
  "./manifest.json",
  "./assets/style.css",
  "./assets/app-core.js",
  "./assets/icon-192.png",
  "./assets/icon-512.png"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(ASSETS)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  // Jangan cache request API Supabase / Google Drive / Gemini
  if (req.method !== "GET" || req.url.includes("supabase.co") || req.url.includes("script.google.com") || req.url.includes("googleapis.com")) {
    return;
  }
  event.respondWith(
    fetch(req)
      .then((res) => {
        const clone = res.clone();
        caches.open(CACHE_NAME).then((cache) => cache.put(req, clone)).catch(() => {});
        return res;
      })
      .catch(() => caches.match(req))
  );
});
