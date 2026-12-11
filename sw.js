// オフラインで開くための仕組み（Service Worker）．tools/build_web.py が作る．
const VERSION = "4d55fe7cce26";
const CACHE = "schedule-web-" + VERSION;
const FILES = [
 "./",
 "index.html",
 "config.js",
 "web.js",
 "sync.js",
 "mobile.js",
 "mobile.css",
 "manifest.json",
 "icons/icon-180.png",
 "icons/icon-192.png",
 "icons/icon-512.png",
 "py/schedule_app.py",
 "py/data_store.py",
 "py/schedule_gui.py",
 "py/web_bridge.py",
 "pyodide/pyodide.mjs",
 "pyodide/pyodide.asm.mjs",
 "pyodide/pyodide.asm.wasm",
 "pyodide/python_stdlib.zip",
 "pyodide/pyodide-lock.json"
];
self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith("schedule-web-") && k !== CACHE)
    .map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
// Pyodide は大きく変わらないので先に端末の保存を使う．ほかは新しい版を取りに行き，つながらなければ端末の保存を使う．
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  if (e.request.method !== "GET" || u.origin !== location.origin) return;
  if (u.pathname.includes("/pyodide/")) {
    e.respondWith(caches.match(e.request).then(r => r || fetch(e.request).then(res => {
      const copy = res.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); return res; })));
    return;
  }
  e.respondWith((async () => {
    const cache = await caches.open(CACHE);
    try {
      const ctl = new AbortController();
      const t = setTimeout(() => ctl.abort(), 4000);
      const res = await fetch(e.request, { signal: ctl.signal, cache: "no-cache" });
      clearTimeout(t);
      if (res.ok) cache.put(e.request, res.clone());
      return res;
    } catch (err) {
      const hit = await cache.match(e.request, { ignoreSearch: true });
      if (hit) return hit;
      if (e.request.mode === "navigate") return (await cache.match("./")) || (await cache.match("index.html")) || Response.error();
      return Response.error();
    }
  })());
});
