/* 100일의 거짓말 전보 앱 일꾼 파일
 * - 화면 파일을 저장해 두고 빨리 열어요. (질문·댓글 데이터는 저장하지 않아요)
 * - 댓글 알림을 받아서 보여 주고, 누르면 질문함으로 열어요.
 */
const VER = 'q100-telegram-v37';
const SHELL = ['./', './index.html', './manifest.json', './images/bg_clean.jpg', './images/bg_paper.jpg', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(VER).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VER).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== location.origin || url.pathname.startsWith('/api/')) return; // 구글 서버·알림 서버는 건드리지 않아요
  if (req.mode === 'navigate' || url.pathname.endsWith('.html') || url.pathname.endsWith('/')) {
    const fresh = fetch(req).then(r => { const copy = r.clone(); caches.open(VER).then(c => c.put('./index.html', copy)); return r; });
    // 1.5초 안에 새 화면이 오면 그걸 쓰고, 늦으면 저장된 화면을 먼저 보여 줘요
    const soon = new Promise(res => setTimeout(() => caches.match('./index.html').then(hit => { if (hit) res(hit); }), 1500));
    e.respondWith(Promise.race([fresh, soon]).catch(() => caches.match('./index.html')));
    return;
  }
  e.respondWith(caches.match(req).then(hit => {
    const net = fetch(req).then(r => { if (r.ok) { const copy = r.clone(); caches.open(VER).then(c => c.put(req, copy)); } return r; }).catch(() => hit);
    return hit || net;
  }));
});

/* 휴대폰 알림 받기 */
self.addEventListener('push', e => {
  let d = {};
  try { d = e.data ? e.data.json() : {}; } catch (err) { d = { body: e.data ? e.data.text() : '' }; }
  const title = d.title || '100일의 거짓말 전보';
  const opts = {
    body: d.body || '새 소식이 있어요.',
    icon: 'icons/icon-192.png',
    badge: 'icons/icon-192.png',
    tag: d.tag || undefined,
    renotify: !!d.tag,
    data: { url: d.url || './index.html#alerts' }
  };
  e.waitUntil(self.registration.showNotification(title, opts));
});
/* 알림을 누르면 앱을 열고 그 화면으로 이동 */
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const target = (e.notification.data && e.notification.data.url) || './index.html#alerts';
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(list => {
    for (const c of list) {
      if (new URL(c.url).origin === location.origin) {
        return c.focus().then(w => (w && 'navigate' in w ? w.navigate(target) : null)).catch(() => self.clients.openWindow(target));
      }
    }
    return self.clients.openWindow(target);
  }));
});
