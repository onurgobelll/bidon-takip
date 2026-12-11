const CACHE = 'bidon-v6.52';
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

self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const u = new URL(e.request.url);
  if (u.hostname.includes('script.google.com') || u.hostname.includes('googleusercontent.com')) return;
  e.respondWith(
    fetch(e.request, { cache: 'no-store' })
      .then(r => {
        if (r && r.status === 200) {
          const kopya = r.clone();
          caches.open(CACHE).then(c => c.put(e.request, kopya)).catch(err => console.warn('SW put hatasi:', err));
        }
        return r;
      })
      .catch(async () => {
        const eslesen = await caches.match(e.request, { ignoreSearch: true });
        if (eslesen) return eslesen;
        if (e.request.mode === 'navigate') {
          return caches.match('./index.html');
        }
        return Response.error();
      })
  );
});
