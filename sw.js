/* Ranel Finance – service worker
 * Halaman aplikasi: network-first (agar pembaruan langsung terasa), cache sebagai cadangan offline.
 * Aset CDN (mesin OCR): cache dahulu selama 30 hari, jadi OCR tetap bisa dipakai offline setelah dimuat sekali.
 * Nama cache ikut nomor versi: saat versi baru aktif, cache versi lama (termasuk "catatuang-v3" dari nama aplikasi sebelumnya)
 * dihapus agar aplikasi lama tidak tersimpan dua kali. */
const CACHE = 'ranel-finance-v12';
const CDN_HOSTS = ['cdn.jsdelivr.net', 'tesseract.projectnaptha.com'];
const CDN_MASA_BERLAKU = 30 * 24 * 60 * 60 * 1000;
const CACHE_WAKTU = CACHE + '-waktu';
const SHELL = ['./index.html', './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png', './icons/icon-maskable-512.png'];

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE)
      .then(cache => cache.addAll(SHELL))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE && k !== CACHE_WAKTU).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

async function networkFirst(request) {
  const cache = await caches.open(CACHE);
  try {
    const fresh = await fetch(request);
    if (fresh && fresh.ok) cache.put(request, fresh.clone());
    return fresh;
  } catch (err) {
    const cached = await cache.match(request);
    if (cached) return cached;
    if (request.mode === 'navigate') return cache.match('./index.html');
    throw err;
  }
}

async function cacheFirst(request) {
  const cached = await caches.match(request);
  if (cached) return cached;
  const fresh = await fetch(request);
  if (fresh && fresh.ok) {
    const cache = await caches.open(CACHE);
    cache.put(request, fresh.clone());
  }
  return fresh;
}

/* Aset CDN (mesin OCR): cache dahulu. Alamatnya sudah terkunci nomor versi sehingga isinya tidak berubah,
 * maka cache dipakai selama 30 hari tanpa mengunduh ulang (menghemat kuota data). Setelah itu diperbarui sekali.
 * Bila cache belum ada atau sudah lewat masa berlaku dan jaringan gagal, cache lama tetap dipakai.
 * Catatan waktu tersimpan di cache terpisah (CACHE_WAKTU) agar tidak menimpa isi berkasnya. */
async function cacheDenganBatasWaktu(request) {
  const cache = await caches.open(CACHE);
  const cached = await cache.match(request);
  if (cached) {
    const tanda = await (await caches.open(CACHE_WAKTU)).match(request.url);
    // Entri lama tanpa catatan waktu (versi aplikasi sebelumnya) dianggap sudah lewat masa berlaku.
    const waktu = tanda ? Number(await tanda.text()) : 0;
    if (Date.now() - waktu < CDN_MASA_BERLAKU) return cached;
  }
  let fresh = null;
  try {
    fresh = await fetch(request);
  } catch (err) {
    if (cached) return cached;
    throw err;
  }
  // respons "opaque" (berkas lintas domain) berstatus 0 tetapi sah untuk disimpan
  if (fresh && (fresh.ok || fresh.type === 'opaque')) {
    await cache.put(request, fresh.clone());
    await (await caches.open(CACHE_WAKTU)).put(request.url, new Response(String(Date.now()), { headers: { 'Content-Type': 'text/plain' } }));
  }
  return cached || fresh;
}

self.addEventListener('fetch', event => {
  const request = event.request;
  if (request.method !== 'GET') return;
  const url = new URL(request.url);
  // Google Sheets selalu lewat jaringan; permintaan bersyarat (If-None-Match) tidak disentuh agar tidak memicu error 304
  if (url.hostname.endsWith('google.com') || url.hostname.endsWith('googleusercontent.com')) return;
  if (request.headers.has('if-none-match') || request.headers.has('range')) return;

  if (url.origin === location.origin) {
    event.respondWith(request.mode === 'navigate' ? networkFirst(request) : cacheFirst(request));
    return;
  }
  if (CDN_HOSTS.includes(url.hostname)) {
    event.respondWith(cacheDenganBatasWaktu(request));
  }
});
