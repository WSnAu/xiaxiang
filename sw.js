/* 下乡记录 · Service Worker
   - 页面/脚本/样式：联网优先（3.5 秒超时回退缓存），保证发布后立即生效
   - 图片与第三方库：缓存优先，离线可用 */
const C='xx-v10';
const CORE=['./','index.html','app.css','app.js','manifest.webmanifest','icon-180.png','icon-192.png','icon-512.png','jszip.min.js','exceljs.min.js'];
const FRESH=/(\/|\.html|\/app\.js|\/app\.css|\.webmanifest)$/;

self.addEventListener('install',e=>{
  self.skipWaiting();
  e.waitUntil(caches.open(C).then(c=>Promise.all(CORE.map(u=>
    fetch(new Request(u,{cache:'reload'})).then(r=>{if(r.ok)return c.put(u,r)}).catch(()=>{})
  ))));
});
self.addEventListener('activate',e=>e.waitUntil(
  caches.keys().then(k=>Promise.all(k.filter(n=>n!==C).map(n=>caches.delete(n)))).then(()=>self.clients.claim())
));

const stash=(q,r)=>{if(r&&r.ok&&r.type==='basic'){const k=r.clone();caches.open(C).then(c=>c.put(q,k)).catch(()=>{})}return r};
const fromCache=(q,nav)=>caches.match(q,{ignoreSearch:true}).then(m=>m||(nav?caches.match('./',{ignoreSearch:true}):undefined));

function networkFirst(q,nav){
  return new Promise(res=>{
    let done=false;const finish=r=>{if(!done&&r){done=true;res(r)}};
    const timer=setTimeout(()=>fromCache(q,nav).then(finish),3500);
    fetch(q.url,{cache:'no-cache',credentials:'same-origin'})
      .then(r=>{clearTimeout(timer);stash(q,r);if(r.ok||!done)finish(r)})
      .catch(()=>{clearTimeout(timer);fromCache(q,nav).then(m=>finish(m||Response.error()))});
  });
}
function cacheFirst(q){
  return fromCache(q,false).then(m=>m||fetch(q).then(r=>stash(q,r)));
}

self.addEventListener('fetch',e=>{
  const q=e.request;if(q.method!=='GET')return;
  const u=new URL(q.url);if(u.origin!==location.origin)return;
  const nav=q.mode==='navigate';
  e.respondWith(nav||FRESH.test(u.pathname)?networkFirst(q,nav):cacheFirst(q));
});
