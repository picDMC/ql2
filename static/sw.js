/* Lưu giao diện trên máy để mở web là hiện ngay. Mã phiên bản được đóng dấu lúc build (generate-config.sh).
   Chỉ đụng tới file giao diện cùng tên miền; dữ liệu /api không lưu ở đây. */
const BUILD = '__BUILD__';
const ON = !BUILD.startsWith('__');   // chưa build (chạy máy mình): không cache
const CACHE = 'qlcl-' + BUILD;
const SHELL = ['/', '/config.js', '/css/app.css', '/data/bieu-mau-nghiem-thu.json',
  ...['boot', 'wake', 'vendor/supabase', 'auth', 'local', 'word', 'render', 'word-template', 'word-ui', 'coc-nhoi', 'sheets', 'app'].map((n) => `/js/${n}.js`)];

self.addEventListener('install', (e) => {
  self.skipWaiting();
  // no-cache: hỏi lại máy chủ, file chưa đổi thì dùng luôn bản trình duyệt vừa tải (304) thay vì tải lần hai
  if (ON) e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL.map((u) => new Request(u, { cache: 'no-cache' })))));
});

self.addEventListener('activate', (e) => e.waitUntil(
  caches.keys().then((ks) => Promise.all(ks.filter((k) => k.startsWith('qlcl-') && k !== CACHE).map((k) => caches.delete(k))))
    .then(() => self.clients.claim())));

self.addEventListener('fetch', (e) => {
  const req = e.request, url = new URL(req.url);
  if (!ON || req.method !== 'GET' || url.origin !== location.origin || req.cache === 'no-store') return;
  const page = req.mode === 'navigate' && (url.pathname === '/' || url.pathname === '/index.html');
  if (!page && !/^\/(config\.js$|css\/|js\/|data\/)/.test(url.pathname)) return;
  const key = page ? '/' : req;
  e.respondWith(caches.open(CACHE).then(async (c) => {
    const hit = await c.match(key);
    if (hit) return hit;
    const res = await fetch(req);
    if (res.ok) c.put(key, res.clone()).catch(() => {});
    return res;
  }));
});
