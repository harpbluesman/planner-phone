/* Keeps the page itself (no lessons) so the planner opens with no signal. Always tries the web first, so updates arrive straight away. */
const C="planner-v1",F=["./","app.js","manifest.webmanifest","icon.svg"];
self.addEventListener("install",e=>{self.skipWaiting();e.waitUntil(caches.open(C).then(c=>c.addAll(F.map(f=>new Request(f,{cache:"reload"})))))});
self.addEventListener("activate",e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==C&&x.startsWith("planner-")).map(x=>caches.delete(x)))).then(()=>self.clients.claim())));
self.addEventListener("fetch",e=>{
  const u=new URL(e.request.url);if(e.request.method!=="GET"||u.origin!==location.origin||!u.href.startsWith(self.registration.scope))return;
  const key=e.request.mode==="navigate"?"./":e.request;
  e.respondWith((async()=>{const c=await caches.open(C);
    try{const r=await Promise.race([fetch(new Request(u.origin+u.pathname,{cache:"no-cache"})),new Promise((_,x)=>setTimeout(x,5000,new Error("slow")))]);if(r.ok)c.put(key,r.clone());return r}
    catch(err){return await c.match(key)||fetch(e.request)}})())});
