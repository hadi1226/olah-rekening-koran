// Service worker Olah Rekening Koran: simpan aplikasi agar bisa dipakai offline,
// dan terima PDF yang dibagikan dari aplikasi lain (menu Bagikan di Android).
// Naikkan VERSION setiap kali file di PRECACHE berubah, supaya cache lama diganti.
const VERSION = 'v10';
const CACHE = 'olah-rk-' + VERSION;
// PDF yang dibagikan disimpan sebentar di sini (hanya di perangkat), lalu dihapus halaman setelah dibaca.
const SHARE_CACHE = 'olah-share';
const PRECACHE = [
  './',
  'index.html',
  'manifest.webmanifest',
  'icons/icon-192.png',
  'icons/icon-512.png',
  'icons/icon-maskable-192.png',
  'icons/icon-maskable-512.png',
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

async function receiveShare(req) {
  const form = await req.formData();
  const pdfs = form.getAll('pdf').filter(f => f && typeof f !== 'string');
  await caches.delete(SHARE_CACHE);
  const cache = await caches.open(SHARE_CACHE);
  await Promise.all(pdfs.map((f, i) => cache.put('shared/' + i, new Response(f, {
    headers: { 'Content-Type': f.type || 'application/pdf', 'X-File-Name': encodeURIComponent(f.name || 'rekening.pdf') }
  }))));
  return Response.redirect('./?share=' + pdfs.length, 303);
}

self.addEventListener('fetch', e => {
  const req = e.request;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;

  if (req.method === 'POST' && url.pathname.endsWith('/share-target')) {
    e.respondWith(receiveShare(req).catch(() => Response.redirect('./?share=0', 303)));
    return;
  }
  if (req.method !== 'GET') return;

  // Halaman: ambil versi terbaru dari jaringan, pakai cache kalau offline.
  if (req.mode === 'navigate') {
    e.respondWith(
      fetch(req)
        .then(res => {
          if (res.ok) {
            const copy = res.clone();
            caches.open(CACHE).then(c => c.put('index.html', copy));
          }
          return res;
        })
        .catch(() => caches.match('index.html'))
    );
    return;
  }

  // Pustaka dan ikon: dari cache dulu, jaringan kalau belum ada.
  e.respondWith(caches.match(req, { ignoreSearch: false }).then(hit => hit || fetch(req)));
});
