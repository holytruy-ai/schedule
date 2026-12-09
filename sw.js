// Сервис-воркер: сайт открывается мгновенно из кэша, а свежая версия подгружается в фоне.
const V = "sched-v3", SHELL = ["./", "index.html", "manifest.json", "icon-192.png"];
self.addEventListener("install", e => {
  e.waitUntil(caches.open(V).then(c => Promise.all(SHELL.map(u => c.add(u).catch(() => {})))).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== V).map(x => caches.delete(x)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  // расписание сайт загружает сам; чужие домены (ntfy, гугл-шрифты и т.п.) не трогаем
  if (e.request.method !== "GET" || u.origin !== location.origin || u.pathname.endsWith("schedule.json")) return;
  e.respondWith(caches.open(V).then(async c => {
    const hit = await c.match(e.request, {ignoreSearch: true});
    const net = fetch(e.request).then(r => { if (r.ok) c.put(e.request, r.clone()); return r; }).catch(() => hit);
    return hit || net;
  }));
});
