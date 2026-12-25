/* 轻记账 Service Worker：离线缓存应用外壳，数据全部保存在本机 localStorage */
var CACHE_PREFIX = "pwa-ledger-";
var CACHE = CACHE_PREFIX + "v0.2.3";
var ASSETS = [
  "./", "./index.html", "./manifest.webmanifest",
  "./icons/icon.svg", "./icons/icon-192.png", "./icons/icon-512.png",
  "./icons/icon-maskable-512.png", "./icons/apple-touch-icon.png"
];

self.addEventListener("install", function (event) {
  event.waitUntil(
    caches.open(CACHE)
      .then(function (cache) { return cache.addAll(ASSETS); })
      .then(function () { return self.skipWaiting(); })
  );
});

self.addEventListener("activate", function (event) {
  event.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(keys.filter(function (key) {
        return key.indexOf(CACHE_PREFIX) === 0 && key !== CACHE;
      }).map(function (key) { return caches.delete(key); }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener("fetch", function (event) {
  var request = event.request;
  if (request.method !== "GET") return;
  var url = new URL(request.url);
  if (url.origin !== self.location.origin) return;

  if (request.mode === "navigate") {
    var navigation = fetch(request).then(function (response) {
      if (!response.ok) return response;
      var copy = response.clone();
      return caches.open(CACHE).then(function (cache) {
        return cache.put(request, copy).then(function () { return response; });
      });
    }).catch(function () {
      return caches.match(request).then(function (cached) {
        return cached || caches.match("./index.html");
      });
    });
    event.respondWith(navigation);
    return;
  }

  var resource = caches.match(request).then(function (cached) {
    if (cached) return cached;
    return fetch(request).then(function (response) {
      if (!response.ok) return response;
      var copy = response.clone();
      return caches.open(CACHE).then(function (cache) {
        return cache.put(request, copy).then(function () { return response; });
      });
    });
  });
  event.respondWith(resource);
});
