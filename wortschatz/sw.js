// Wortschatz Trainer moved to https://saarizvi43.github.io/wortschatz/
// This replaces the old service worker: it clears the old offline cache,
// unregisters itself and sends open windows to the new address.
self.addEventListener('install', function () { self.skipWaiting(); });
self.addEventListener('activate', function (e) {
  e.waitUntil(
    caches.keys()
      .then(function (ks) { return Promise.all(ks.filter(function (k) { return k.indexOf('wst-') === 0; }).map(function (k) { return caches.delete(k); })); })
      .then(function () { return self.registration.unregister(); })
      .then(function () { return self.clients.matchAll({ type: 'window' }); })
      .then(function (cs) { cs.forEach(function (c) { c.navigate('https://saarizvi43.github.io/wortschatz/'); }); })
  );
});
