// Î‘Î»Î»Î¬Î¾Ï„Îµ Ï„Î·Î½ Î­ÎºÎ´Î¿ÏƒÎ· ÏƒÎµ ÎºÎ¬Î¸Îµ Î±Î»Î»Î±Î³Î® Î±ÏÏ‡ÎµÎ¯Ï‰Î½, ÏŽÏƒÏ„Îµ Ï„Î± tablet Î½Î± Ï€Î¬ÏÎ¿Ï…Î½ Ï„Î· Î½Î­Î± Î­ÎºÎ´Î¿ÏƒÎ·
const CACHE = 'vrilissiakos-form-v7';
const ASSETS = [
  './',
  'index.html',
  'styles.css',
  'app.js',
  'logo.png',
  'manifest.webmanifest',
  'icons/icon-192.png',
  'icons/icon-512.png',
  'icons/maskable-512.png',
  'icons/apple-touch-icon.png'
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// Network-first: online Ï€Î±Î¯ÏÎ½ÎµÎ¹ Ï„Î·Î½ Ï„ÎµÎ»ÎµÏ…Ï„Î±Î¯Î± Î­ÎºÎ´Î¿ÏƒÎ·, offline Î´Î¿Ï…Î»ÎµÏÎµÎ¹ Î±Ï€ÏŒ Ï„Î·Î½ cache
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith(
    fetch(req)
      .then(res => {
        if (res.ok) {
          const copy = res.clone();
          caches.open(CACHE).then(c => c.put(req, copy));
        }
        return res;
      })
      .catch(() => caches.match(req, { ignoreSearch: true }).then(r => r || caches.match('index.html')))
  );
});
