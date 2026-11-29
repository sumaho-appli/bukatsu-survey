// ホーム画面に「インストール」できるようにするための最小限のサービスワーカー
// 保存（キャッシュ）はしないので、ページを直せばすぐ新しい版が出る。
// 回答の送信（Apps Script宛て）には関わらない。
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;
  e.respondWith(fetch(req));
});
