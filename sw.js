var CACHE='hkm-v2';
var ASSETS=['./manifest.json','./xlsx.full.min.js','./icon-192.png','./icon-512.png'];
self.addEventListener('install',function(e){
  e.waitUntil(caches.open(CACHE).then(function(c){ return c.addAll(ASSETS); }).then(function(){ return self.skipWaiting(); }));
});
self.addEventListener('activate',function(e){
  e.waitUntil(caches.keys().then(function(ks){ return Promise.all(ks.filter(function(k){ return k!==CACHE; }).map(function(k){ return caches.delete(k); })); }).then(function(){ return self.clients.claim(); }));
});
self.addEventListener('fetch',function(e){
  var u=e.request.url;
  if(u.indexOf('script.google.com')>=0||u.indexOf('script.googleusercontent.com')>=0) return;
  if(e.request.method!=='GET') return;
  var isDoc = e.request.mode==='navigate' || u.indexOf('index.html')>=0 || u.endsWith('/weekly-movements/');
  if(isDoc){
    e.respondWith(fetch(e.request).then(function(r){ var cl=r.clone(); caches.open(CACHE).then(function(c){ c.put('./index.html',cl); }); return r; })
      .catch(function(){ return caches.match('./index.html'); }));
    return;
  }
  e.respondWith(caches.match(e.request).then(function(hit){
    if(hit) return hit;
    return fetch(e.request).then(function(r){ if(r&&r.status===200){ var cl=r.clone(); caches.open(CACHE).then(function(c){ c.put(e.request,cl); }); } return r; });
  }));
});
