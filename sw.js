// Офлайн-кэш «Личной сводки следователя»
const V="svodka-v10";
const SHELL=["./","index.html","manifest.webmanifest","icons/icon-192.png","icons/icon-512.png","icons/apple-touch-icon.png","icons/owner.jpg","data/items.json","data/guides.json","data/photos.json"];
self.addEventListener("install",e=>{e.waitUntil(caches.open(V).then(c=>c.addAll(SHELL)).then(()=>self.skipWaiting()))});
self.addEventListener("activate",e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==V).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
self.addEventListener("fetch",e=>{
  const r=e.request;if(r.method!=="GET")return;
  const u=new URL(r.url);
  const net=()=>fetch(r).then(res=>{if(res.ok||res.type==="opaque"){const cp=res.clone();caches.open(V).then(c=>c.put(u.origin===location.origin?u.pathname:r,cp))}return res});
  // данные и страница: сначала сеть, без сети — кэш
  if(u.origin===location.origin&&(u.pathname.endsWith(".json")||r.mode==="navigate"||u.pathname.endsWith("/")||u.pathname.endsWith(".html"))){
    const fresh=()=>fetch(u.href,{cache:"no-store",credentials:"same-origin"}).then(res=>{if(res.ok){const cp=res.clone();caches.open(V).then(c=>c.put(u.pathname,cp))}return res});
    e.respondWith(fresh().catch(()=>caches.match(u.pathname,{ignoreSearch:true}).then(m=>m||caches.match("index.html"))));return;
  }
  // иконки, шрифты: сначала кэш
  e.respondWith(caches.match(u.origin===location.origin?u.pathname:r,{ignoreSearch:true}).then(m=>m||net()));
});
