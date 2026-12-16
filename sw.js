const CACHE_NAME = 'hafalan-30j-v1';

self.addEventListener('install', (event) => {
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(self.clients.claim());
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  const url = event.request.url;
  if (url.includes('script.google.com') || url.includes('alquran.cloud')) return;
  event.respondWith(
    fetch(event.request).catch(() => caches.match(event.request))
  );
});