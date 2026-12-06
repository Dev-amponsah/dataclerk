// DataClerk web app – works offline: every file of the app is kept on the device; new versions replace them.
const CACHE = "dataclerk-app-1.3.0";
const FILES = ["./", "index.html", "app.js", "payroll.js", "pdfs.js", "manifest.webmanifest", "icon-192.png", "icon-512.png",
  "icon-maskable-192.png", "icon-maskable-512.png", "lib/pdf-lib.min.js", "lib/xlsx.mini.min.js", "lib/fflate.min.js", "lib/ed25519.js", "lib/msal-browser.min.js", "mail.js", "tools.js", "tools-ui.js"];
// a new version waits until the person presses "Update now" (or closes every DataClerk tab)
self.addEventListener("install", (e) => e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES))));
self.addEventListener("message", (e) => { if (e.data === "update-now") self.skipWaiting(); });
self.addEventListener("activate", (e) => e.waitUntil(caches.keys()
  .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener("fetch", (e) => {
  if (e.request.method !== "GET" || new URL(e.request.url).origin !== location.origin) return;
  // the page itself: newest when online, the kept copy when offline; everything else from the kept copy first
  if (e.request.mode === "navigate") {
    e.respondWith(fetch(e.request).then((r) => { const copy = r.clone(); caches.open(CACHE).then((c) => c.put("index.html", copy)); return r; })
      .catch(() => caches.match("index.html")));
    return;
  }
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then((hit) => hit || fetch(e.request)));
});
