// Guarda Ciclos Sigatoka en el equipo para que abra al instante y funcione sin señal.
const CACHE='sigatoka-cot-v27';
const FILES=['./','index.html','sigatoka.css','sigatoka.js','extras.js','manifest.webmanifest','icon.svg','icon-180.png','icon-192.png','icon-512.png','icon-maskable.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(FILES.map(f=>new Request(f,{cache:'reload'})))).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(n=>n.startsWith('sigatoka-')&&n!==CACHE).map(n=>caches.delete(n)))).then(()=>self.clients.claim()))});
// Con internet siempre trae la versión nueva (así los cambios se ven al momento); sin señal usa la copia guardada.
self.addEventListener('fetch',e=>{
  if(e.request.method!=='GET'||new URL(e.request.url).origin!==location.origin)return;
  e.respondWith(caches.open(CACHE).then(async c=>{
    const net=fetch(e.request,{cache:'no-cache'}).then(r=>{if(r.ok)c.put(e.request,r.clone());return r});
    const espera=new Promise(ok=>setTimeout(ok,4000));
    try{const r=await Promise.race([net,espera.then(()=>null)]);if(r)return r}catch(x){}
    const hit=await c.match(e.request,{ignoreSearch:true});if(hit){e.waitUntil(net.catch(()=>{}));return hit}
    return net.catch(async()=>(e.request.mode==='navigate'&&await c.match('index.html'))||Response.error());
  }));
});
