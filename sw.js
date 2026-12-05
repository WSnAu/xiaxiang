/* 下乡记录 · Service Worker (v11)
   - 应用壳文件（HTML / CSS / JS / Manifest / 图标）：Stale-While-Revalidate，缓存 0ms 秒开 + 后台静默更新
   - 导出大库（jszip / exceljs）：按需加载并缓存，不阻塞首屏与安装 */
const C='xx-v11';
const CORE=['./','index.html','app.css','app.js','manifest.webmanifest','icon-180.png','icon-192.png','icon-512.png'];
const SHELL=/(\/|\.html|\/app\.js|\/app\.css|\.webmanifest)$/;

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

/* 缓存优先 0ms 秒开 + 后台静默刷新 */
function staleWhileRevalidate(e,q,nav){
  const bg=fetch(q.url,{cache:'no-cache',credentials:'same-origin'})
    .then(r=>stash(q,r))
    .catch(()=>null);
  e.waitUntil(bg);
  return fromCache(q,nav).then(m=>m||bg.then(r=>r||Response.error()));
}

/* 静态大库与图片：缓存优先 */
function cacheFirst(q){
  return fromCache(q,false).then(m=>m||fetch(q).then(r=>stash(q,r)));
}

self.addEventListener('fetch',e=>{
  const q=e.request;if(q.method!=='GET')return;
  const u=new URL(q.url);if(u.origin!==location.origin)return;
  const nav=q.mode==='navigate';
  e.respondWith(nav||SHELL.test(u.pathname)?staleWhileRevalidate(e,q,nav):cacheFirst(q));
});
