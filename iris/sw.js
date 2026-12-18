// イリス：ネット優先。GitHub側の障害（エラー画面）や圏外の時は、前回保存した画面を表示する
const C="iris-v24-1",FILES=["./","./index.html","./manifest.webmanifest","./icon-192.png","./icon-512.png","./icon-180.png","./gas/Code.gs"];
self.addEventListener("install",e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(FILES.map(f=>new Request(f,{cache:"reload"})))));self.skipWaiting()});
self.addEventListener("activate",e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==C).map(k=>caches.delete(k)))));self.clients.claim()});
self.addEventListener("fetch",e=>{
  const u=new URL(e.request.url);if(e.request.method!=="GET"||u.origin!==location.origin)return;
  e.respondWith((async()=>{
    const cached=()=>caches.match(e.request,{ignoreSearch:true}).then(r=>r||(e.request.mode==="navigate"?caches.match("./index.html"):undefined));
    try{
      const r=e.request.mode==="navigate"?await fetch(u.href,{cache:"no-store",credentials:"same-origin"}):await fetch(e.request,{cache:"no-cache"}); // 毎回サーバーに最新か確認（iPhone側の10分保存を待たない）
      if(r.ok){const cp=r.clone();caches.open(C).then(c=>c.put(e.request,cp));return r}
      return (await cached())||r; // 5xx等：保存済みの画面があればそちらを表示
    }catch(err){return (await cached())||Response.error()}
  })());
});
