// Prism Sync service worker — offline app shell. Same-origin only; never caches or sees teacher files.
const CACHE = "prism-sync-1.2.0-k-spo-prod-2026-202612051109";
const SHELL = ["./", "index.html", "app.css", "app.js", "worker.js", "manifest.webmanifest", "update/manifest.json",
  "engine/zip.js", "engine/xlsx.js", "engine/zones.js", "engine/fingerprint.js", "engine/maps.js", "engine/migrate.js", "engine/report.js", "engine/styles.js", "engine/format.js", "engine/pkg.js", "engine/trust.js", "engine/filekey.js",
  "data/profiles.json", "templates/Skill_Prism_Impact_1.5.1_Premium.xlsx",
  "assets/img/prism.svg", "assets/img/icon.svg", "assets/img/icon-192.png", "assets/img/icon-512.png", "assets/img/crystal-file.svg", "assets/img/shield.svg"];
self.addEventListener("install", (e) => e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting())));
self.addEventListener("activate", (e) => e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k.startsWith("prism-sync-") && k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener("fetch", (e) => {
  const u = new URL(e.request.url); if (e.request.method !== "GET" || u.origin !== location.origin) return;
  if (u.pathname.endsWith("/update/manifest.json")) { e.respondWith(fetch(e.request).catch(() => caches.match("update/manifest.json"))); return; }
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then((r) => r || fetch(e.request)));
});
