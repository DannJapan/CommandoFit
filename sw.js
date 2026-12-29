// Commando Fit service worker: opens the app with no signal, and quickly on a weak one.
// Bump VERSION whenever index.html changes so phones pick up the new version.
// Audio, photos and fonts live in their own caches and survive updates. Audio files carry a number (?v=) set in index.html.
// Bump MEDIA only if a photo is replaced under the same file name.
const VERSION = 'cff-v61', MEDIA = 'cff-media-1', FONTS = 'cff-fonts-1', WAIT = 2000;
const SHELL = ['./', 'index.html', 'manifest.webmanifest', 'local-backend.js', 'icons/icon-180.png', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/mark-sm.png'];
const isMedia = u => /\/(audio|photos)\/[^?]+\.(mp3|json|webp|jpe?g|png)$/i.test(u.pathname) && !/\/photos\.json$/.test(u.pathname);

self.addEventListener('install', e => {
  e.waitUntil((async () => {
    await (await caches.open(VERSION)).addAll(SHELL.map(u => new Request(u, { cache: 'reload' })));
    await self.skipWaiting();
  })());
});
self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    const media = await caches.open(MEDIA), fonts = await caches.open(FONTS);
    for (const k of await caches.keys()) {
      if (!k.startsWith('cff-') || k === VERSION || k === MEDIA || k === FONTS) continue;
      const old = await caches.open(k);                                   // carry over what the last version already downloaded
      for (const req of await old.keys()) {
        const u = new URL(req.url), mine = u.origin === location.origin;
        if (mine ? !isMedia(u) : !/\.(googleapis|gstatic)\.com$/.test(u.hostname)) continue;
        const to = mine && /\/audio\//.test(u.pathname) && !u.search ? u.href + '?v=1' : req, box = mine ? media : fonts;
        if (!(await box.match(to))) { const res = await old.match(req); if (res) await box.put(to, res).catch(() => {}); }
      }
      await caches.delete(k);
    }
    await self.clients.claim();
  })());
});

// Audio and photos: the saved copy, or the network once. A new number replaces the old recording.
async function fromMedia(e) {
  const c = await caches.open(MEDIA), hit = await c.match(e.request); if (hit) return hit;
  try {
    const res = await fetch(e.request);
    if (res.status === 200) { const copy = res.clone(), path = new URL(e.request.url).pathname;
      e.waitUntil((async () => { for (const k of await c.keys()) if (k.url !== e.request.url && new URL(k.url).pathname === path) await c.delete(k); await c.put(e.request, copy); })().catch(() => {})); }
    return res;
  } catch (err) { const old = await c.match(e.request, { ignoreSearch: true }); if (old) return old; throw err; }
}
// Fonts: saved after first use. If the font list is slow the first time, the app opens without it.
async function fromFonts(e) {
  const c = await caches.open(FONTS), hit = await c.match(e.request); if (hit) return hit;
  const net = fetch(e.request).then(res => { if (res.ok || res.type === 'opaque') e.waitUntil(c.put(e.request, res.clone()).catch(() => {})); return res; });
  if (new URL(e.request.url).hostname !== 'fonts.googleapis.com') return net;
  const none = () => new Response('', { headers: { 'Content-Type': 'text/css' } });
  e.waitUntil(net.catch(() => {}));
  return Promise.race([net.catch(none), new Promise(r => setTimeout(() => r(none()), WAIT))]);
}
// The app itself: the newest copy if it arrives in time, otherwise the saved one (the newest is kept for next time).
async function fromShell(e) {
  const req = e.request, c = await caches.open(VERSION), hit = (await c.match(req, { ignoreSearch: true })) || (req.mode === 'navigate' ? await c.match('index.html') : undefined);
  const net = fetch(req).then(res => { if (res.status === 200) e.waitUntil(c.put(req, res.clone()).catch(() => {})); return res; });
  if (!hit) return net;
  e.waitUntil(net.catch(() => {}));
  return Promise.race([net.then(res => res.ok || res.type === 'opaqueredirect' ? res : hit).catch(() => hit), new Promise(r => setTimeout(() => r(hit), WAIT))]);
}
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || e.request.headers.has('range')) return;       // data goes straight to the sheet
  if (url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com') return e.respondWith(fromFonts(e));
  if (url.origin !== location.origin || /\/sw\.js$/.test(url.pathname)) return;
  e.respondWith(isMedia(url) ? fromMedia(e) : fromShell(e));
});
