// DİKKAT: Bu adı değiştirme. Değişince OCR dosyalarının (tesseract) önbelleği silinir, hepsi yeniden iner ve okuma yavaşlar.
// Yeni sürümler zaten arka planda güncellenir, ad değişmesine gerek yok.
const CACHE = 'bidon-v6.64';
const DOSYALAR = [
  './',
  './index.html',
  './manifest.json',
  './icon-192.png',
  './icon-512.png',
  './icon-192-maskable.png',
  './icon-512-maskable.png'
];

self.addEventListener('install', e => {
  self.skipWaiting();
  e.waitUntil(
    caches.open(CACHE).then(c =>
      Promise.allSettled(
        DOSYALAR.map(u => c.add(u).catch(err => console.warn('SW onbellek atlandi:', u, err)))
      )
    )
  );
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// Önbellekten anında aç (yavaş el terminali için), arkada güncelle: yeni sürüm bir sonraki açılışta gelir.
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const u = new URL(e.request.url);
  if (u.hostname.includes('script.google.com') || u.hostname.includes('googleusercontent.com')) return;
  const ag = fetch(e.request, { cache: 'no-store' }).then(r => {
    if (r && (r.status === 200 || r.type === 'opaque')) {
      const kopya = r.clone();
      caches.open(CACHE).then(c => c.put(e.request, kopya)).catch(err => console.warn('SW put hatasi:', err));
    }
    return r;
  });
  e.waitUntil(ag.catch(() => {}));
  e.respondWith((async () => {
    const onbellek = await caches.match(e.request, { ignoreSearch: true });
    if (onbellek) return onbellek;
    try { return await ag; }
    catch (_) {
      if (e.request.mode === 'navigate') {
        const a = await caches.match('./index.html');
        if (a) return a;
      }
      return Response.error();
    }
  })());
});
