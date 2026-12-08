/* =========================================================================
   PDFCTM · Service worker: guarda la app en el equipo para usarla sin
   conexión y para poder instalarla.
   Al cambiar archivos, sube el número de VERSION para que se actualice.
   ========================================================================= */
const VERSION = 'pdfctm-v1.0.4';
const ASSETS = [
    './',
    './css/app.css',
    './css/converter.css',
    './css/excel-editor.css',
    './css/pdf-editor.css',
    './css/ppt-editor.css',
    './css/word-editor.css',
    './icons/apple-touch-icon.png',
    './icons/favicon.svg',
    './icons/file-csv.png',
    './icons/file-docx.png',
    './icons/file-pdf.png',
    './icons/file-pptx.png',
    './icons/file-xlsx.png',
    './icons/icon-192.png',
    './icons/icon-512.png',
    './icons/icon-maskable-512.png',
    './index.html',
    './js/convert/converter.js',
    './js/convert/exporters.js',
    './js/convert/importers.js',
    './js/core/app.js',
    './js/core/icons.js',
    './js/core/main.js',
    './js/core/ui.js',
    './js/editors/excel-editor.js',
    './js/editors/pdf-editor.js',
    './js/editors/ppt-editor.js',
    './js/editors/signature.js',
    './js/editors/word-editor.js',
    './manifest.webmanifest',
    './vendor/docx-html.iife.js',
    './vendor/docx-math.iife.js',
    './vendor/docx.iife.js',
    './vendor/exceljs.min.js',
    './vendor/html-to-pdfmake.js',
    './vendor/jspdf.umd.min.js',
    './vendor/jspreadsheet.css',
    './vendor/jspreadsheet.js',
    './vendor/jsuites.css',
    './vendor/jsuites.js',
    './vendor/jszip.min.js',
    './vendor/mammoth.browser.min.js',
    './vendor/pdf-lib.min.js',
    './vendor/pdf.min.js',
    './vendor/pdf.worker.min.js',
    './vendor/pdfmake.min.js',
    './vendor/pptxgen.bundle.js',
    './vendor/vfs_fonts.js',
    './vendor/xlsx.full.min.js',
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(VERSION).then((cache) => cache.addAll(ASSETS)).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== VERSION).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  // Navegación: siempre la app (funciona sin conexión)
  if (req.mode === 'navigate') {
    event.respondWith(
      fetch(req).then((res) => {
        const copy = res.clone();
        caches.open(VERSION).then((c) => c.put('./index.html', copy));
        return res;
      }).catch(() => caches.match('./index.html'))
    );
    return;
  }

  // Archivos: primero la copia local, si no existe se descarga y se guarda
  event.respondWith(
    caches.match(req, { ignoreSearch: true }).then((hit) => hit || fetch(req).then((res) => {
      if (res.ok) {
        const copy = res.clone();
        caches.open(VERSION).then((c) => c.put(req, copy));
      }
      return res;
    }))
  );
});
