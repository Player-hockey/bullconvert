// BullConvert service worker: приложение открывается без сети,
// а библиотеки из vendor/ после первого использования берутся из кэша.
const VERSION = 'bc-v113';
const SHELL = `${VERSION}-shell`;
// Библиотеки в vendor/ лежат по путям с номером версии — их кэш не сбрасывается при обновлении
const LIBS = 'bc-vendor-1';
const SHELL_FILES = [
  './', 'index.html', 'clean.js', 'app.js', 'ui.js', 'bull.js', 'style.css', 'footer.css', 'doc.css', 'doc.js', 'about.html', 'manifest.webmanifest',
  'bullconvert.svg', 'bullconvert-rose.svg', 'bullconvert-blue.svg', 'bullconvert.ico', 'icon-192.png', 'icon-512.png', 'licenses.html', 'pdftools.js', 'extras.js', 'i18n.js', 'office.js', 'richdoc.js', 'docx.js', 'formats.js', 'formats2.js', 'math.js', 'sign.js', 'officetools.js', 'officetools2.js', 'xlsx.js', 'scan.js', 'dxf.js', 'codecs.js', 'charts.js', 'mp3.js', 'pdfmake-worker.js', 'privacy.html', 'consent.html', 'consent.js', 'site-config.js', 'perf-config.js',
];

// На публичном сайте файлы программы берутся из кэша (мгновенное открытие); на своём сервере — из сети
const CACHE_FIRST = self.location.hostname.endsWith('github.io');

self.addEventListener('install', (e) => {
  // cache: 'reload' — мимо HTTP-кэша браузера, чтобы новая версия не смешалась со старыми файлами
  e.waitUntil(caches.open(SHELL)
    .then((c) => c.addAll(SHELL_FILES.map((f) => new Request(f, { cache: 'reload' }))))
    .then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (!k.startsWith(VERSION) && k !== LIBS) await caches.delete(k);
    await self.clients.claim();
  })());
});

// Изоляция страницы (COOP/COEP): нейросети считают сразу на всех ядрах процессора — в разы быстрее.
// GitHub Pages таких заголовков не отдаёт, поэтому добавляем их здесь.
function isolate(res) {
  if (!res || res.type === 'opaque' || res.status === 0 || res.headers.get('Cross-Origin-Embedder-Policy')) return res;
  const h = new Headers(res.headers);
  h.set('Cross-Origin-Opener-Policy', 'same-origin');
  h.set('Cross-Origin-Embedder-Policy', 'credentialless');
  h.set('Cross-Origin-Resource-Policy', 'same-origin');
  return new Response(res.body, { status: res.status, statusText: res.statusText, headers: h });
}

self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // API сервера (КОМПАС, архивы) — только по сети
  if (url.origin === location.origin && url.pathname.startsWith('/api/')) return;

  // Библиотеки, шрифты и модели (vendor/): версии зафиксированы в путях — сначала кэш
  if (url.origin === location.origin && url.pathname.includes('/vendor/')) {
    e.respondWith((async () => {
      const cached = await caches.match(req, { cacheName: LIBS });
      if (cached) return isolate(cached);
      const res = await fetch(req);
      if (res.ok && res.status === 200) (await caches.open(LIBS)).put(req, res.clone());
      return isolate(res);
    })());
    return;
  }

  // Публичный сайт: файлы программы — сразу из кэша этой версии. Страница открывается мгновенно
  // даже при медленной или пропадающей сети. Новая версия приходит целиком: браузер сам проверяет sw.js,
  // новый service worker заранее скачивает все файлы, и при следующем открытии работает уже она.
  if (url.origin === location.origin && CACHE_FIRST) {
    e.respondWith((async () => {
      const cache = await caches.open(SHELL);
      const key = req.mode === 'navigate' && /\/$/.test(url.pathname) ? 'index.html' : req;
      const cached = await cache.match(key, { ignoreSearch: true });
      if (cached) return isolate(cached);
      try {
        const res = await fetch(req);
        if (res.ok && res.status === 200) cache.put(req, res.clone());
        return isolate(res);
      } catch {
        return isolate((await caches.match(req, { ignoreSearch: true })) || (await cache.match('index.html')));
      }
    })());
    return;
  }

  // Компьютер владельца и домашняя сеть (быстрый локальный сервер): сначала сеть — правки видны сразу, без сети — кэш
  if (url.origin === location.origin) {
    e.respondWith((async () => {
      try {
        const res = await fetch(req);
        if (res.ok) (await caches.open(SHELL)).put(req, res.clone());
        return isolate(res);
      } catch {
        return isolate((await caches.match(req, { ignoreSearch: true })) || (await caches.match('index.html')));
      }
    })());
    return;
  }
});
