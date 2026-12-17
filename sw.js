// Service worker de la app AM Cautivo: permite instalarla en el móvil y
// abrirla rápido. Siempre intenta descargar la versión más reciente de la
// web; solo usa la copia guardada si no hay conexión. Los datos (servidor de
// Google) nunca se guardan aquí.
const CACHE = 'amc-v6';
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

// Avisos («push»): llegan SIN contenido (por privacidad). Al recibir uno, el móvil pregunta al servidor el texto
// con la dirección de su suscripción (acción «avisoPush»). Si no puede, enseña un aviso genérico.
async function apiURL() {
  try { const t = await (await fetch('config.js', { cache: 'no-cache' })).text(); return (t.match(/API_URL:\s*'([^']+)'/) || [])[1] || ''; } catch (e) { return ''; }
}
async function textoAviso() {
  try {
    const sub = await self.registration.pushManager.getSubscription(), url = await apiURL();
    if (!sub || !url) return null;
    const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'avisoPush', ep: sub.endpoint }) });
    const j = await r.json();
    return j && j.ok && j.data ? j.data : null;
  } catch (e) { return null; }
}
self.addEventListener('push', e => {
  e.waitUntil(textoAviso().then(d => self.registration.showNotification((d && d.t) || 'AM Cautivo', {
    body: (d && d.b) || 'Tienes un aviso nuevo. Toca para abrir la app.',
    icon: 'iconos/icono-192.png',
    badge: 'iconos/badge-96.png',   // icono pequeño de la barra de Android: silueta blanca del escudo sobre transparente
    tag: 'amc-' + Date.now(),
    data: { url: (d && d.u) || './' }
  })));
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
