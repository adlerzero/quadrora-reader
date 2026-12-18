const cacheName='quadrora-direct-2'
const files=["./rules.js","./", "./index.html", "./app.js", "./cloud.js", "./panels.js", "./pdfscan.js", "./app.webmanifest", "./apple-touch-icon.png", "./quadrora.svg", "./vendor/libarchive/libarchive.js", "./vendor/libarchive/libarchive.wasm", "./vendor/libarchive/worker-bundle.js", "./vendor/msal/msal-browser.min.js", "./vendor/pdfjs/pdf.min.mjs", "./vendor/pdfjs/pdf.worker.min.mjs"]
const local=new Set(files.map(path=>new URL(path,self.registration.scope).pathname))
self.addEventListener('install',e=>e.waitUntil((async()=>{
 const cache=await caches.open(cacheName)
 await cache.addAll(files.map(f=>new Request(new URL(f,self.registration.scope),{cache:'reload'})))
 await self.skipWaiting()
})()))
self.addEventListener('activate',e=>e.waitUntil((async()=>{
 for(const name of await caches.keys())if(name.startsWith('quadrora-direct-')&&name!==cacheName)await caches.delete(name)
 await self.clients.claim()
})()))
self.addEventListener('fetch',e=>{
 const url=new URL(e.request.url)
 if(e.request.method!=='GET'||url.origin!==location.origin||!local.has(url.pathname))return
 e.respondWith(caches.open(cacheName).then(async c=>await c.match(url.origin+url.pathname)||fetch(e.request)))
})
