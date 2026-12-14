// 헬스장에서 인터넷이 끊겨도 열리도록 앱 파일을 저장해 둔다.
// 저장본을 바로 보여주고, 뒤에서 새 버전을 받아 다음 실행 때 쓴다.
const CACHE = 'workout-app';
const FILES = [
  './', 'style.css', 'app.js', 'xlsx.js', 'program.js', 'manifest.webmanifest',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch-icon.png',
];

self.addEventListener('install', (event) => {
  event.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (event) => event.waitUntil(self.clients.claim()));

self.addEventListener('fetch', (event) => {
  const { request } = event;
  if (request.method !== 'GET' || !request.url.startsWith(self.registration.scope)) return;
  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    const saved = await cache.match(request, { ignoreSearch: true });
    const fresh = fetch(request, { cache: 'no-cache' }).then(async (res) => {
      if (res.ok) await cache.put(request, res.clone());
      return res;
    });
    if (!saved) return fresh;
    event.waitUntil(fresh.catch(() => {}));
    return saved;
  })());
});
