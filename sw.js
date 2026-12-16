// Guarda la app en el celular para que abra sin internet.
// Con internet siempre trae la versión más nueva; sin internet usa la copia guardada.
const VERSION = 'mibazar-v3';
const FILES = ['./', 'index.html', 'manifest.json', 'icon-192.png', 'icon-512.png', 'logo.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return; // la sincronización va directo a Google
  // Primero intenta internet (para recibir mejoras). Si no hay señal, o la señal es tan mala
  // que tarda más de 3 segundos, abre la copia guardada en el celular.
  const red = fetch(e.request).then(r => {
    if (r.ok) { const copy = r.clone(); caches.open(VERSION).then(c => c.put(e.request, copy)); }
    return r;
  });
  const guardado = () => caches.match(e.request, { ignoreSearch: true });
  const espera = new Promise(res => setTimeout(res, 3000)).then(guardado);
  e.respondWith(Promise.race([red, espera]).then(r => r || red).catch(() => guardado().then(r => r || red)));
});
