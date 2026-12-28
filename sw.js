const V='conserves-a378168e24',F=['./', 'index.html', 'local.js', 'zxing.js', 'manifest.webmanifest', 'icone-192.png', 'icone-512.png']
self.oninstall=e=>e.waitUntil(caches.open(V).then(c=>c.addAll(F.map(f=>new Request(f,{cache:'reload'})))).then(()=>self.skipWaiting()))
self.onactivate=e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith('conserves-')&&x!==V).map(x=>caches.delete(x)))).then(()=>clients.claim()))
self.onfetch=e=>{if(e.request.method==='GET'&&new URL(e.request.url).origin===location.origin)e.respondWith(caches.open(V).then(c=>c.match(e.request,{ignoreSearch:true})).then(r=>r||fetch(e.request)))}
