/* sw.js —— 离线可用（网络优先，断网回落到缓存） */
var CACHE = 'wensmile-score-v20261217-1240'; // 排名删除与总表修复，更新离线缓存
var SHARECODE = 'CHZSSC6P7N';
var Q = '?sharecode=' + SHARECODE;

/* 注意：这个站点的每个文件都必须带 sharecode 才放行（否则 403），
   所以下面所有地址都带上参数，避免把「403 错误页」缓存进来。 */
var ASSETS = [
  './index.html' + Q,
  './styles.css' + Q,
  './app.js' + Q,
  './projects.js' + Q,
  './quota.js' + Q,
  './local-auth.js' + Q,
  './config.js' + Q,
  './manifest.json' + Q,
  './icon-192.png' + Q,
  './icon-512.png' + Q,
  './apple-touch-icon.png' + Q,
  './splash.jpg' + Q,
  './vendor/xlsx.full.min.js' + Q,
  './vendor/workbuddy-cloud-sdk.js' + Q
];

self.addEventListener('install', function (e) {
  e.waitUntil(
    caches.open(CACHE).then(function (c) {
      // 逐个抓，单个失败不影响整体安装（避免一个文件挂掉导致新版本永远装不上）
      return Promise.all(ASSETS.map(function (u) {
        return c.add(u).catch(function () { /* 忽略单个失败 */ });
      }));
    }).then(function () { return self.skipWaiting(); })
  );
});

self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys().then(function (ks) {
      return Promise.all(ks.map(function (k) {
        return k !== CACHE && k.indexOf('wensmile-score-') === 0 ? caches.delete(k) : null;
      }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET') return;
  var url;
  try { url = new URL(req.url); } catch (err) { return; }
  // 只缓存本站资源；云端接口（别的域名）交给网络，失败就算了
  if (url.origin !== location.origin) return;

  // 主屏图标（PWA）打开时可能把 ?sharecode=… 弄丢，服务端就会回「链接不完整」。
  // 这里把参数补回去，图标照旧能开，不用重装。
  if (req.mode === 'navigate' &&
      (url.pathname === '/' || url.pathname === '/index.html') &&
      !url.searchParams.get('sharecode')) {
    e.respondWith(Response.redirect(location.origin + '/' + Q, 302));
    return;
  }

  e.respondWith(
    fetch(req).then(function (res) {
      // 403/404 不写进缓存，免得以后断网时回放错误页
      if (res && res.status === 200 && res.type === 'basic') {
        var copy = res.clone();
        caches.open(CACHE).then(function (c) { c.put(req, copy); }).catch(function () {});
      }
      return res;
    }).catch(function () {
      return caches.match(req).then(function (hit) {
        return hit || caches.match('./index.html' + Q);
      });
    })
  );
});
