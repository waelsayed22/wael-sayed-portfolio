const CACHE_VERSION = 'wael-sayed-resume-v1.1.2';
const PRECACHE_ASSETS = [
  '/',
  '/index.html',
  '/manifest.json',
  '/icon.svg',
  '/images/about-me.jpg',
  '/downloads/Wael_Sayed_ATS_Alignerr.pdf',
  '/downloads/Wael_Sayed_ATS_Alignerr.docx',
  '/downloads/Wael_Sayed_Corporate_Executive.pdf',
  '/downloads/Wael_Sayed_Corporate_Executive.docx',
  '/downloads/Wael_Sayed_Modern_Tech.pdf',
  '/downloads/Wael_Sayed_Modern_Tech.docx',
  '/downloads/Wael_Sayed_Bilingual_Creative.pdf',
  '/downloads/Wael_Sayed_Bilingual_Creative.docx'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_VERSION).then((cache) => cache.addAll(PRECACHE_ASSETS))
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_VERSION).map((k) => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('message', (event) => {
  if (event.data && event.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  const url = new URL(event.request.url);
  if (url.origin !== self.location.origin) return;

  event.respondWith(
    caches.match(event.request).then((cached) => {
      if (cached) return cached;
      return fetch(event.request).then((response) => {
        if (!response || response.status !== 200 || response.type !== 'basic') {
          return response;
        }
        const clone = response.clone();
        caches.open(CACHE_VERSION).then((cache) => cache.put(event.request, clone));
        return response;
      });
    })
  );
});
