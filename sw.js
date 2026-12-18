/* Suivi technique IMACAB: lets the application open without network (factory, phone).
   Network first, so every update arrives as soon as there is network; the saved copy is used only when the network does not answer. */
const CACHE = 'suivi-technique-v2';
const SHELL = ['./', 'index.html', 'manifest.webmanifest', 'js/head.js', 'js/config.js', 'js/core.js', 'js/app.js', 'vendor/firebase.js', 'img/logo.png', 'img/icon-192.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request, u = new URL(req.url);
  if (req.method !== 'GET' || u.origin !== location.origin) return; /* Firebase and Google requests are not touched */
  if (/\.apk$|version\.json$/.test(u.pathname)) return; /* always from the network */
  e.respondWith(netFirst(req));
});
async function netFirst(req) {
  const c = await caches.open(CACHE);
  const net = fetch(req).then(res => { if (res.ok && res.type === 'basic') c.put(req, res.clone()); return res; });
  net.catch(() => {});
  const saved = () => c.match(req, { ignoreSearch: true }).then(h => h || (req.mode === 'navigate' ? c.match('index.html') : undefined));
  try {
    /* slow network: after 6 s, use the saved copy if there is one, else keep waiting */
    return await Promise.race([net, new Promise(ok => setTimeout(ok, 6000)).then(async () => (await saved()) || net)]);
  } catch (err) {
    const h = await saved();
    if (h) return h;
    throw err;
  }
}
