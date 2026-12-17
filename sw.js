// オフラインでも開けるようにするための service worker。
// アプリのファイルを最初に全部キャッシュし、以後はキャッシュから返す（キャッシュ優先）。
// アプリを更新したときは CACHE の版を上げること（上げないと端末は古いファイルを使い続ける）。
const CACHE = 'denshi-kokuban-v8';

// sw.js の場所を基準にした相対パス（GitHub Pages のサブパスでも動く）
const ASSETS = [
  './',
  './index.html',
  './manifest.webmanifest',
  './css/style.css',
  './js/app.js',
  './js/auth.js',
  './js/board.js',
  './js/boardform.js',
  './js/compose.js',
  './js/config.js',
  './js/db.js',
  './js/editor.js',
  './js/errors.js',
  './js/exif.js',
  './js/export.js',
  './js/graph.js',
  './js/photosync.js',
  './js/placer.js',
  './js/store.js',
  './js/sync.js',
  './js/syncstate.js',
  './js/ui.js',
  './js/uploader.js',
  './js/views-photo.js',
  './js/views-settings.js',
  './js/views-setup.js',
  './js/views-shoot.js',
  './js/zip.js',
  './js/vendor/msal-browser.min.js',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-maskable-512.png',
  './icons/apple-touch-icon.png',
];

self.addEventListener('install', (event) => {
  event.waitUntil(caches.open(CACHE).then((c) => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k.startsWith('denshi-kokuban-') && k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim()),
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;
  if (req.mode === 'navigate') {
    // 画面を開くときは、どの URL でもキャッシュした index.html を返す
    event.respondWith(
      caches.match(new URL('./index.html', self.registration.scope).href).then((r) => r || fetch(req)),
    );
    return;
  }
  event.respondWith(caches.match(req, { ignoreSearch: true }).then((r) => r || fetch(req)));
});
