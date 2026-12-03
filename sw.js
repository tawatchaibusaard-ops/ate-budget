const CACHE_NAME = "ate-budget-shell-v33";
const SHELL_ASSETS = [
  "./",
  "./index.html",
  "./manifest.json?v=w3",
  "./brand-logo-float.png?v=w3",
  "./icon-180.png?v=w3",
  "./icon-192.png?v=w3",
  "./icon-512.png?v=w3"
];

self.addEventListener("install", event => {
  event.waitUntil(
    caches.open(CACHE_NAME).then(cache => cache.addAll(SHELL_ASSETS))
  );
  self.skipWaiting();
});

self.addEventListener("activate", event => {
  event.waitUntil(
    caches.keys().then(keys =>
      Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", event => {
  const url = new URL(event.request.url);

  // Never cache Google Apps Script or Supabase API sync requests
  if (
    url.hostname.includes("google.com") ||
    url.hostname.includes("googleusercontent.com") ||
    url.hostname.includes("supabase.co") ||
    event.request.method !== "GET"
  ) {
    return;
  }

  // Network-first for HTML so updates arrive immediately, fallback to cache when offline
  if (event.request.mode === "navigate" || url.pathname.endsWith(".html") || url.pathname.endsWith("/")) {
    event.respondWith(
      fetch(event.request)
        .then(res => {
          const copy = res.clone();
          caches.open(CACHE_NAME).then(cache => cache.put(event.request, copy));
          return res;
        })
        .catch(() => caches.match("./index.html"))
    );
    return;
  }

  // Cache-first for static icons/manifest
  event.respondWith(
    caches.match(event.request).then(cached => cached || fetch(event.request))
  );
});
