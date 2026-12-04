const C='xx-v9',X='https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js';
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(C).then(async c=>{
  await c.addAll(['./','index.html','manifest.webmanifest','icon-180.png','icon-192.png','icon-512.png','jszip.min.js']);
  try{await c.put(X,await fetch(X,{mode:'no-cors'}))}catch(e){}}))});
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(n=>n!=C).map(n=>caches.delete(n)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{const q=e.request;if(q.method!='GET')return;
  const u=new URL(q.url);
  if(u.origin!=location.origin&&q.url!=X)return;
  const isNav=q.mode==='navigate'||u.pathname.endsWith('/')||u.pathname.endsWith('/index.html');
  if(isNav){
    e.respondWith(fetch(q,{cache:'no-cache'}).then(r=>{if(r&&r.ok){const k=r.clone();caches.open(C).then(c=>c.put(q,k))}return r}).catch(()=>caches.match(q,{ignoreSearch:true})));
    return;
  }
  e.respondWith(caches.match(q,{ignoreSearch:true}).then(m=>{
    const f=fetch(q).then(r=>{if(r&&(r.ok||r.type=='opaque')){const k=r.clone();caches.open(C).then(c=>c.put(q,k))}return r}).catch(()=>m);
    return m||f}))});
