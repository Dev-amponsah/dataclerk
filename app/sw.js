// DataClerk web app – works offline: every file of the app is kept on the device; new versions replace them.
const CACHE = "dataclerk-app-1.4.0";
const FILES = ["./", "index.html", "app.js", "payroll.js", "pdfs.js", "manifest.webmanifest", "icon-192.png", "icon-512.png",
  "icon-maskable-192.png", "icon-maskable-512.png", "lib/pdf-lib.min.js", "lib/xlsx.mini.min.js", "lib/fflate.min.js", "lib/ed25519.js", "lib/msal-browser.min.js", "mail.js", "tools.js", "templates.js", "tools-ui.js"];
// a new version waits until the person presses "Update now" (or closes every DataClerk tab)
self.addEventListener("install", (e) => e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES))));
self.addEventListener("message", (e) => { if (e.data === "update-now") self.skipWaiting(); });
self.addEventListener("activate", (e) => e.waitUntil(caches.keys()
  .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener("fetch", (e) => {
  if (e.request.method !== "GET" || new URL(e.request.url).origin !== location.origin) return;
  // newest from the internet when there is a connection (so the page and its scripts always match),
  // the kept copy when offline or when the network is too slow
  e.respondWith((async () => {
    const cache = await caches.open(CACHE);
    const key = e.request.mode === "navigate" ? "index.html" : e.request;
    try {
      const response = await Promise.race([fetch(e.request, { cache: "no-cache" }),
        new Promise((_r, reject) => setTimeout(() => reject(new Error("slow")), 6000))]);
      if (response.ok) cache.put(key, response.clone());
      return response;
    } catch (error) {
      const kept = await cache.match(key, { ignoreSearch: true });
      if (kept) return kept;
      throw error;
    }
  })());
});
