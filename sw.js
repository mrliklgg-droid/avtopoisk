const CACHE='avtopoisk-v8';
const assets=['./','index.html','styles.css?v=7','app.js?v=7','manifest.webmanifest','xlsx.full.min.js','tesseract.min.js?v=7','worker.min.js','tesseract-core-lstm.wasm.js','eng.traineddata','icon-180.png','icon-192.png','icon-512.png'];
self.oninstall=e=>e.waitUntil((async()=>{
  const cache=await caches.open(CACHE);
  await cache.addAll(assets.map(path=>new Request(new URL(path,self.registration.scope),{cache:'reload'})));
  await self.skipWaiting();
})());
self.onactivate=e=>e.waitUntil((async()=>{
  for(const name of await caches.keys())if(/^avtopoisk-v\d+$/.test(name)&&name!==CACHE)await caches.delete(name);
  await self.clients.claim();
})());
self.onmessage=e=>{if(e.data==='version')e.source.postMessage({avtopoisk:7})};
self.onfetch=e=>{
  const r=e.request;
  if(r.method!=='GET'||!r.url.startsWith(self.registration.scope))return;
  e.respondWith(caches.open(CACHE).then(async cache=>
    (await cache.match(r,{ignoreSearch:r.mode==='navigate'}))||fetch(r)));
};
