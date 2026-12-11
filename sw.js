/* Riying Laoshi – service worker: cho phép cài trang học như ứng dụng và mở nhanh hơn.
   Trang học (hoc.html) luôn lấy bản mới nhất từ mạng; chỉ khi mất mạng mới dùng bản đã lưu.
   Không lưu dữ liệu tài khoản, video hay âm thanh. Đổi số phiên bản dưới đây để xóa bộ nhớ cũ. */
const CACHE = 'riying-v1';
self.addEventListener('install', (e) => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(['hoc.html', 'banh-bao.png', 'logo-icon.png', 'icon-192.png'])).catch(() => {}));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (/script\.google|googleusercontent|youtube|ytimg|googlevideo/.test(url.hostname)) return;   // máy chủ tài khoản, video: luôn đi thẳng
  if (/\.(mp4|webm|mp3|wav|m4a)$/i.test(url.pathname)) return;
  const fresh = req.mode === 'navigate' || /\.(html|xlsx|webmanifest)$/i.test(url.pathname);
  if (fresh) {
    e.respondWith(fetch(req).then((res) => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then((c) => c.put(req, copy)); }
      return res;
    }).catch(() => caches.match(req).then((m) => m || caches.match('hoc.html'))));
    return;
  }
  if (url.origin === self.location.origin || url.hostname === 'cdn.jsdelivr.net' || /fonts\.(googleapis|gstatic)\.com/.test(url.hostname)) {
    // Ảnh, phông chữ, thư viện: dùng bản đã lưu cho nhanh, đồng thời tải bản mới về cho lần sau.
    e.respondWith(caches.open(CACHE).then((c) => c.match(req).then((hit) => {
      const net = fetch(req).then((res) => { if (res.ok || res.type === 'opaque') c.put(req, res.clone()); return res; }).catch(() => hit);
      return hit || net;
    })));
  }
});
