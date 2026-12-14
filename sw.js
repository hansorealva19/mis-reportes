/* Permite usar la app sin internet */
const VERSION = 'registro-fiscal-v14';
const ARCHIVOS = [
  './', 'index.html', 'manifest.webmanifest', 'css/estilos.css',
  'js/config.js', 'js/logo.js', 'js/respaldo.js', 'js/xlsx.js', 'vendor/jszip.min.js', 'js/core.js', 'js/excel.js', 'js/importar.js', 'js/imprimir.js', 'js/app.js',
  'vendor/exceljs.min.js', 'img/logo.png', 'img/icon-192.png', 'img/icon-512.png'
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(ARCHIVOS.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

// Primero intenta la red (para recibir actualizaciones) y si no hay internet usa la copia guardada
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  // Solo los archivos de la propia app; Google y Drive van siempre directo (no se guardan en el teléfono)
  if (new URL(e.request.url).origin !== self.location.origin) return;
  e.respondWith(
    fetch(e.request, { cache: 'no-cache' }) // siempre pregunta al servidor si hay una versión nueva
      .then(r => { const copia = r.clone(); caches.open(VERSION).then(c => c.put(e.request, copia)); return r; })
      .catch(() => caches.match(e.request, { ignoreSearch: true }))
  );
});
