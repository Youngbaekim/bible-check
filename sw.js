// 1426 성경통독 service worker (youngbaekim.github.io/bible-check/)
// VERSION은 deploy.ps1이 배포할 때마다 자동으로 바꿉니다.
// 같은 주소의 다른 앱(bible, devotion 등)과 저장공간을 함께 쓰므로 'bcheck-'로 시작하는 것만 만들고 지웁니다.
const VERSION = '20261128-204050';
const SHELL = 'bcheck-shell-' + VERSION;
const BYPASS = ['script.google.com', 'script.googleusercontent.com'];   // 기록 저장 서버는 항상 네트워크

self.addEventListener('install', e => {
  e.waitUntil(caches.open(SHELL).then(c => c.addAll(['./', 'manifest.json', 'icons/check-192.png'])).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k.startsWith('bcheck-') && k !== SHELL).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});
// 화면 파일: 네트워크 우선(항상 최신), 오프라인이면 저장본
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const u = new URL(req.url);
  if (BYPASS.some(h => u.hostname.includes(h))) return;
  if (!u.href.startsWith(self.registration.scope)) return;
  e.respondWith(
    fetch(req).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(SHELL).then(c => c.put(req, copy)); }
      return res;
    }).catch(() => caches.match(req, { ignoreSearch: true }).then(r => r || caches.match('./')))
  );
});
