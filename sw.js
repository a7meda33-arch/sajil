// يخزن ملفات البرنامج في التلفون. الدرجات ليست هنا، مكانها تخزين المتصفح.
const NAME = 'sajil-eecb96ce';
const FILES = [
 "./",
 "app.js",
 "autosave.js",
 "export.js",
 "fonts.css",
 "fonts/kufi-arabic-700.woff2",
 "fonts/kufi-latin-700.woff2",
 "fonts/plex-arabic-400.woff2",
 "fonts/plex-arabic-500.woff2",
 "fonts/plex-arabic-700.woff2",
 "fonts/plex-latin-400.woff2",
 "fonts/plex-latin-500.woff2",
 "fonts/plex-latin-700.woff2",
 "icons/apple-180.png",
 "icons/icon-192.png",
 "icons/icon-512.png",
 "icons/maskable-512.png",
 "lib/exceljs.min.js",
 "lib/jspdf.umd.min.js",
 "lib/xlsx.full.min.js",
 "logo.js",
 "manifest.json",
 "pwa.js",
 "reader.js"
];
self.addEventListener('install', e => e.waitUntil(caches.open(NAME).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n.startsWith('sajil-') && n !== NAME).map(n => caches.delete(n)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith((async () => {
    const c = await caches.open(NAME);
    const hit = e.request.mode === 'navigate' ? await c.match('./') : await c.match(e.request, { ignoreSearch: true });
    return hit || fetch(e.request);
  })());
});
