/* Service worker: app offline beschikbaar maken en foto's uit IndexedDB tonen. */
const VERSIE = 'km-20261204134745';
const BESTANDEN = [
  './', './index.html', './local.js', './manifest.webmanifest',
  './icons/icon-192.png', './icons/icon-512.png',
  './fonts/maven-pro-latin-400-normal.woff2', './fonts/maven-pro-latin-700-normal.woff2', './fonts/maven-pro-latin-900-normal.woff2',
  './vendor/xlsx.full.min.js', './vendor/jspdf.umd.min.js', './vendor/exifr.full.umd.js', './vendor/exceljs.min.js', './vendor/leaflet/leaflet.js', './vendor/leaflet/leaflet.css',
  './assets/dh-automation-technology_op-blauw.png', './assets/dh-automation-technology_op-wit.png',
  './assets/dh-production-systems_op-wit.png', './assets/dh-logistic-systems_op-wit.png', './assets/dh-software-solutions_op-wit.png'
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSIE).then(c => c.addAll(BESTANDEN)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSIE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

function foto(id) {
  return new Promise(ok => {
    const r = indexedDB.open('km-fotos', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('blobs');
    r.onerror = () => ok(null);
    r.onsuccess = () => {
      const g = r.result.transaction('blobs').objectStore('blobs').get(id);
      g.onsuccess = () => ok(g.result || null);
      g.onerror = () => ok(null);
    };
  });
}

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (url.origin === location.origin && e.request.method === 'POST' && url.pathname.endsWith('/share')) {
    e.respondWith((async () => {
      try {
        const fd = await e.request.formData(), f = fd.get('foto');
        if (f) await new Promise(ok => {
          const r = indexedDB.open('km-fotos', 1);
          r.onupgradeneeded = () => r.result.createObjectStore('blobs');
          r.onerror = () => ok();
          r.onsuccess = () => { const tx = r.result.transaction('blobs', 'readwrite'); tx.objectStore('blobs').put(f, '__gedeeld'); tx.oncomplete = () => ok(); tx.onerror = () => ok(); };
        });
      } catch (err) {}
      return Response.redirect(new URL('./?gedeeld', location.href).href, 303);
    })());
    return;
  }
  if (url.origin !== location.origin || e.request.method !== 'GET') return; // API's gaan gewoon naar internet
  const m = url.pathname.match(/\/_blob\/([^/]+)$/);
  if (m) {
    e.respondWith(foto(decodeURIComponent(m[1])).then(b => b ? new Response(b) : new Response('', { status: 404 })));
    return;
  }
  const isPagina = e.request.mode === 'navigate' || url.pathname.endsWith('/index.html');
  if (isPagina) {
    // eerst internet (zodat updates meteen binnenkomen), anders de opgeslagen versie
    e.respondWith(fetch(e.request).then(r => {
      const kopie = r.clone(); caches.open(VERSIE).then(c => c.put('./index.html', kopie)); return r;
    }).catch(() => caches.match('./index.html')));
    return;
  }
  e.respondWith(caches.match(e.request).then(h => h || fetch(e.request).then(r => {
    if (r.ok) { const kopie = r.clone(); caches.open(VERSIE).then(c => c.put(e.request, kopie)); }
    return r;
  })));
});
