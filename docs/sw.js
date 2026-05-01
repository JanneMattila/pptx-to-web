// pptx2web viewer service worker
// - Versioned cache for app shell + slide images.
// - cache-first for slides and index.json (offline-friendly).
// - network-first (with cache fallback) for the app shell (HTML/JS/CSS).
// - Pre-caches slide URLs on demand via postMessage({type:"PRECACHE", urls}).

const VERSION = "v1";
const SHELL_CACHE = `pptx2web-shell-${VERSION}`;
const SLIDES_CACHE = `pptx2web-slides-${VERSION}`;

const SHELL_ASSETS = [
  "./",
  "index.html",
  "app.js",
  "styles.css",
  "manifest.webmanifest",
];

self.addEventListener("install", (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(SHELL_CACHE);
    await cache.addAll(SHELL_ASSETS);
    self.skipWaiting();
  })());
});

self.addEventListener("activate", (event) => {
  event.waitUntil((async () => {
    const keep = new Set([SHELL_CACHE, SLIDES_CACHE]);
    const names = await caches.keys();
    await Promise.all(names.map((n) => keep.has(n) ? null : caches.delete(n)));
    await self.clients.claim();
  })());
});

self.addEventListener("message", (event) => {
  const data = event.data || {};
  if (data.type === "PRECACHE" && Array.isArray(data.urls)) {
    event.waitUntil(precacheSlides(data.urls));
  }
});

async function precacheSlides(urls) {
  const cache = await caches.open(SLIDES_CACHE);
  // Best-effort, sequential to be gentle on slow links.
  for (const url of urls) {
    try {
      const match = await cache.match(url);
      if (match) continue;
      const res = await fetch(url, { cache: "no-cache" });
      if (res.ok) await cache.put(url, res.clone());
    } catch (_) {
      // Ignore individual failures; user can retry by reloading online.
    }
  }
}

function isSlideRequest(url) {
  // Treat anything ending in a known image extension OR /index.json as deck content.
  return /\.(png|jpe?g|webp|gif)$/i.test(url.pathname) || /\/index\.json$/i.test(url.pathname);
}

function isShellRequest(req, url) {
  if (req.mode === "navigate") return true;
  if (url.origin !== self.location.origin) return false;
  return /\.(html|js|css|webmanifest)$/i.test(url.pathname) || url.pathname.endsWith("/");
}

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  const url = new URL(req.url);

  if (isSlideRequest(url)) {
    event.respondWith(cacheFirst(req, SLIDES_CACHE));
    return;
  }

  if (isShellRequest(req, url)) {
    event.respondWith(networkFirst(req, SHELL_CACHE));
    return;
  }
  // Default: pass through.
});

async function cacheFirst(req, cacheName) {
  const cache = await caches.open(cacheName);
  const cached = await cache.match(req, { ignoreSearch: false });
  if (cached) return cached;
  try {
    const res = await fetch(req);
    if (res && res.ok) cache.put(req, res.clone());
    return res;
  } catch (e) {
    // Last-ditch: try ignoring search params.
    const fallback = await cache.match(req, { ignoreSearch: true });
    if (fallback) return fallback;
    throw e;
  }
}

async function networkFirst(req, cacheName) {
  const cache = await caches.open(cacheName);
  try {
    const res = await fetch(req);
    if (res && res.ok) cache.put(req, res.clone());
    return res;
  } catch (e) {
    const cached = await cache.match(req, { ignoreSearch: true });
    if (cached) return cached;
    // Final fallback for navigations: serve index.html.
    if (req.mode === "navigate") {
      const shell = await cache.match("index.html");
      if (shell) return shell;
    }
    throw e;
  }
}
