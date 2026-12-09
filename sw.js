/* LENKA – rychlé spuštění: aplikace se načte z telefonu, na pozadí se aktualizuje. */
const CACHE = 'lenka-v2';
const SOUBORY = ['./', 'index.html', 'sprava.html', 'styl.css', 'spolecne.js', 'logo.png', 'ikona-192.png', 'ikona-512.png', 'ikona-180.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SOUBORY)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;   // API a Disk nikdy z cache
  e.respondWith(caches.open(CACHE).then(async c => {
    const ulozena = await c.match(e.request, { ignoreSearch: true });
    const sit = fetch(e.request).then(r => { if (r.ok) c.put(e.request, r.clone()); return r; }).catch(() => ulozena);
    return ulozena || sit;
  }));
});
