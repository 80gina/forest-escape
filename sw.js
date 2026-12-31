/* 숲에서 인터넷이 끊겨도 앱이 열리게 한다. 인터넷이 되면 늘 새 것을 먼저 받는다 */
const BOX = 'forest-escape-2', CORE = ['./', 'config.js', 'vendor/jsQR.js', 'manifest.webmanifest', 'icon.svg', 'maps/hill.jpg'];
self.addEventListener('install', e => { e.waitUntil(caches.open(BOX).then(c => c.addAll(CORE)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(L => Promise.all(L.filter(k => k.startsWith('forest-escape-') && k !== BOX).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request, u = new URL(r.url);
  if (r.method !== 'GET' || u.origin !== location.origin || !u.pathname.startsWith(new URL('./', location).pathname)) return;
  if (/\/(handout|help)\//.test(u.pathname)) return; // 활동지 PDF와 도움 영상은 커서 저장하지 않는다
  const key = r.mode === 'navigate' ? './' : r;
  const old = () => caches.open(BOX).then(c => c.match(key, { ignoreSearch: true }));
  e.respondWith((async () => {
    const fresh = fetch(r).then(async x => { if (x.ok) (await caches.open(BOX)).put(key, x.clone()); return x; });
    fresh.catch(() => {});
    const slow = new Promise(res => setTimeout(async () => { const x = await old(); if (x) res(x); }, 5000));
    try { return await Promise.race([fresh, slow]); } catch (err) { return (await old()) || Response.error(); }
  })());
});
