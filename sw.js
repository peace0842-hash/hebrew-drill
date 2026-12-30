// 히브리어 변화형 10분: 오프라인에서도 열리도록 파일을 저장해 둔다.
// 앱을 고친 뒤에는 아래 버전 숫자를 올리면 예전 저장분이 지워진다.
const CACHE = 'hebrew-drill-v1';
const CORE = ['./', 'index.html', 'config.js', 'cards.json', 'manifest.webmanifest', 'icons/icon.svg', 'icons/icon-192.png', 'icons/icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  const fonts = url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com';
  // 구글 시트 동기화 요청(script.google.com)은 건드리지 않고 그대로 보낸다.
  if (url.origin !== location.origin && !fonts) return;
  if (url.pathname.endsWith('/config.js')) {
    // 설정 파일은 고치면 바로 반영되도록 새것을 먼저 받는다.
    e.respondWith(fetch(req).then(res => { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); return res; }).catch(() => caches.match(req)));
    return;
  }
  if (req.mode === 'navigate') {
    // 화면은 새 버전을 먼저 받고, 인터넷이 없으면 저장분으로 연다.
    e.respondWith(fetch(req).then(res => { const copy = res.clone(); caches.open(CACHE).then(c => c.put('index.html', copy)); return res; }).catch(() => caches.match('index.html')));
    return;
  }
  // 그 밖의 파일과 글꼴은 저장분을 먼저 쓰고, 없으면 받아서 저장한다.
  e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(res => {
    if (res.ok || res.type === 'opaque') { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
    return res;
  })));
});
