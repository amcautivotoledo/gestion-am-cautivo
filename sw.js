// Service worker de la app AM Cautivo: permite instalarla en el móvil y
// abrirla rápido. Siempre intenta descargar la versión más reciente de la
// web; solo usa la copia guardada si no hay conexión. Los datos (servidor de
// Google) nunca se guardan aquí.
const CACHE = 'amc-v4';
const BASICOS = ['./', 'index.html', 'escudo.png', 'manifest.webmanifest', 'iconos/icono-192.png', 'iconos/escudo-cargo.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(BASICOS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;
  e.respondWith(
    // «no-cache»: pregunta siempre al servidor si hay versión nueva (sin esperar a que caduque la copia del navegador)
    fetch(e.request.url, { cache: 'no-cache', credentials: 'same-origin' }).then(r => {
      if (r.ok) { const copia = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copia)); }
      return r;
    }).catch(() => caches.match(e.request).then(r => r || caches.match('index.html')))
  );
});

// Avisos («push»): llegan sin contenido (por privacidad), así que el texto es fijo.
// Hoy solo los manda el servidor cuando entra una solicitud nueva de incorporación.
self.addEventListener('push', e => {
  let d = {};
  try { d = e.data ? e.data.json() : {}; } catch (er) {}
  e.waitUntil(self.registration.showNotification(d.title || 'Nueva solicitud de incorporación', {
    body: d.body || 'Alguien ha rellenado el formulario para entrar en la agrupación. Toca para revisarla en Secretaría.',
    icon: 'iconos/icono-192.png',
    tag: 'sol-' + Date.now(),
    data: { url: d.url || './#junta/secretaria/solicitudes' }
  }));
});

self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = new URL((e.notification.data && e.notification.data.url) || './', self.registration.scope).href;
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(cs => {
    const c = cs.find(x => x.url.startsWith(self.registration.scope));
    if (c) return c.focus().then(w => (w && w.navigate ? w.navigate(url).catch(() => w) : w));
    return self.clients.openWindow(url);
  }));
});
