// 資產紀錄與交易規劃：離線快取（只快取介面檔案，不快取任何資料請求）
// 介面（index.html）有網路時一律先抓最新版（最多等 4 秒），沒網路才用快取 → 推送新版後，下次打開就是新版。
const SHELL = 'ladder-shell-451a3031';
const RUNTIME = 'ladder-runtime';
const FILES = ['./', 'index.html', 'manifest.webmanifest', 'icon-180.png', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(SHELL).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  // 只清自己的舊快取：同一個 github.io 網域的其他 App（例如研究室裡的 BTC 網格體檢台）共用快取空間
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => /^ladder-/.test(k) && k !== SHELL && k !== RUNTIME).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
/** 先上網抓（略過瀏覽器的 HTTP 快取，只做輕量的版本比對），逾時或離線才用快取 */
function networkFirst(req, cacheKey) {
  return caches.open(SHELL).then(c => {
    const net = fetch(req.url, { cache: 'no-cache', credentials: 'same-origin' }).then(res => {
      // Safari 不接受「轉址過」的回應直接拿來顯示頁面：複製成一般回應
      if (res && res.redirected) res = new Response(res.body, { status: res.status, statusText: res.statusText, headers: res.headers });
      if (res && res.ok) c.put(cacheKey || req, res.clone());
      return res;
    });
    const fallback = () => c.match(cacheKey || req, { ignoreSearch: true }).then(hit => hit || net);
    return new Promise(resolve => {
      let done = false;
      const t = setTimeout(() => { if (!done) { done = true; resolve(fallback()); } }, 4000);
      net.then(res => { if (!done) { done = true; clearTimeout(t); resolve(res); } })
        .catch(() => { if (!done) { done = true; clearTimeout(t); resolve(fallback()); } });
    });
  });
}
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;                       // 同步（POST）一律直接走網路
  const url = new URL(req.url);
  if (url.origin === location.origin) {
    if (/\/version\.json$/.test(url.pathname)) return;    // 版本檢查：永遠直接問伺服器
    const rel = url.pathname.slice(new URL(self.registration.scope).pathname.length);
    // App 本身（根目錄或 index.html）：先抓網路、存成 index.html
    if (rel === '' || rel === 'index.html') { e.respondWith(networkFirst(req, new URL('index.html', self.registration.scope).href)); return; }
    // 研究室工具的頁面（lab/…）：也先抓網路，各自存一份，離線時用上次的
    if (req.mode === 'navigate' || /^lab\/[^?]*\/(index\.html)?$/.test(rel)) { e.respondWith(networkFirst(req, url.origin + url.pathname)); return; }
    // 圖示、manifest：先用快取，背景更新
    e.respondWith(caches.open(SHELL).then(c => c.match(req, { ignoreSearch: true }).then(hit => {
      const net = fetch(req).then(res => { if (res.ok) c.put(req, res.clone()); return res; }).catch(() => hit);
      return hit || net;
    })));
    return;
  }
  if (url.hostname === 'cdnjs.cloudflare.com') {             // PDF 元件：第一次用到時快取
    e.respondWith(caches.open(RUNTIME).then(c => c.match(req).then(hit => hit || fetch(req).then(res => { if (res.ok) c.put(req, res.clone()); return res; }))));
  }
  // 其他（Apps Script、CoinGecko…）不處理，直接走網路
});
self.addEventListener('message', e => { if (e.data === 'skipWaiting') self.skipWaiting(); });
