/* NPDF service worker: the site keeps working without internet.
   The page (index.html) is fetched from the network first, so updates arrive by themselves.
   Libraries, fonts and office.js are served from the cache. If you change office.js or a file in vendor/ or fonts/,
   change VERSION below so every visitor downloads the new copy. */
const VERSION = "npdf-2026-12-02";
const CORE = [
  "./",
  "manifest.webmanifest",
  "icons/icon-192.png",
  "vendor/pdf-lib.min.js",
  "vendor/pdf.min.js",
  "vendor/pdf.worker.min.js",
  "vendor/jszip.min.js",
  "fonts/onest-latin-400-normal.woff2",
  "fonts/onest-latin-500-normal.woff2",
  "fonts/onest-latin-600-normal.woff2",
  "fonts/onest-latin-700-normal.woff2",
  "fonts/onest-cyrillic-400-normal.woff2",
  "fonts/onest-cyrillic-500-normal.woff2",
  "fonts/onest-cyrillic-600-normal.woff2",
  "fonts/onest-cyrillic-700-normal.woff2"
];
const PAGE = new URL("./", self.registration.scope).href;

self.addEventListener("install", e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});

self.addEventListener("activate", e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k.startsWith("npdf-") && k !== VERSION).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

/* Page: network first, cache if the network is down or slower than 4 seconds. */
async function page(req) {
  const cache = await caches.open(VERSION);
  const net = fetch(req).then(r => {
    if (r.ok && r.type === "basic") cache.put(PAGE, r.clone());
    return r;
  });
  net.catch(() => {});
  const slow = new Promise(res => setTimeout(res, 4000));
  try {
    const r = await Promise.race([net, slow.then(() => null)]);
    if (r) return r;
  } catch (e) {}
  const hit = await cache.match(PAGE);
  if (hit) return hit;
  return net;
}

/* Everything else (libraries, fonts, icons): cache first; files fetched for the first time
   are stored too, so the HEIC converter works offline after one use. */
async function asset(req) {
  const cache = await caches.open(VERSION);
  const hit = await cache.match(req, { ignoreSearch: true });
  if (hit) return hit;
  const r = await fetch(req);
  if (r.ok && r.type === "basic") cache.put(req, r.clone());
  return r;
}

self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;
  if (req.mode === "navigate") e.respondWith(page(req));
  else e.respondWith(asset(req));
});
