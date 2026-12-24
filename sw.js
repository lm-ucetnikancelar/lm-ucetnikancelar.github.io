/* LENKA – rychlé spuštění a práce bez signálu.
 * Stránky (HTML) se berou vždy čerstvé ze sítě, z paměti jen bez signálu.
 * Ostatní soubory z paměti, na pozadí se obnoví. Ochrana proti HTTP cache GitHubu (cache: 'no-cache'). */
const CACHE = 'lenka-v14';
const SOUBORY = ['./', 'index.html', 'sprava.html', 'ucetni.html', 'styl.css', 'spolecne.js', 'logo.png', 'ikona-192.png', 'ikona-512.png', 'ikona-180.png', 'ikona-admin-192.png', 'ikona-ucetni-192.png', 'ikona-odesilatel-192.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE)
    .then(c => c.addAll(SOUBORY.map(u => new Request(u, { cache: 'reload' }))))
    .then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;   // API a Disk nikdy z paměti
  const stranka = e.request.mode === 'navigate' || /\.html$|\/$/.test(url.pathname);
  e.respondWith(caches.open(CACHE).then(async c => {
    const ulozena = await c.match(e.request, { ignoreSearch: true });
    const sit = fetch(e.request, { cache: 'no-cache' })
      .then(r => { if (r.ok) c.put(e.request, r.clone()); return r; })
      .catch(() => ulozena);
    return stranka ? sit : (ulozena || sit);
  }));
});

// Klepnutí na připomínku „doklady čekají na Wi-Fi“ → otevřít (nebo přepnout na) aplikaci
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = (e.notification.data && e.notification.data.url) || './';
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(l => {
    const okno = l.find(c => new URL(c.url).pathname === new URL(url).pathname);
    return okno ? okno.focus() : self.clients.openWindow(url);
  }));
});
