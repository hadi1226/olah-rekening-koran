// Service worker Olah Rekening Koran: simpan aplikasi agar bisa dipakai offline.
// Naikkan VERSION setiap kali file di PRECACHE berubah, supaya cache lama diganti.
const VERSION = 'v1';
const CACHE = 'olah-rk-' + VERSION;
const PRECACHE = [
  './',
  'index.html',
  'manifest.webmanifest',
  'icons/icon-192.png',
  'icons/icon-512.png',
  'vendor/pdf.min.js',
  'vendor/pdf.worker.min.js',
  'vendor/exceljs.min.js',
  'vendor/jszip.min.js'
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(PRECACHE)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k.startsWith('olah-rk-') && k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;

  // Halaman: ambil versi terbaru dari jaringan, pakai cache kalau offline.
  if (req.mode === 'navigate') {
    e.respondWith(
      fetch(req)
        .then(res => {
          const copy = res.clone();
          caches.open(CACHE).then(c => c.put('index.html', copy));
          return res;
        })
        .catch(() => caches.match('index.html'))
    );
    return;
  }

  // Pustaka dan ikon: dari cache dulu, jaringan kalau belum ada.
  e.respondWith(caches.match(req).then(hit => hit || fetch(req)));
});
