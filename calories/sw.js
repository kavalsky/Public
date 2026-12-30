// Always tries the published copy first, so updates show at once; the saved copy is for when there is no signal.
const NAME='calories';
addEventListener('install',e=>{skipWaiting();e.waitUntil(caches.open(NAME).then(c=>c.addAll(['./','foods.js','config.js','firebase.js','manifest.json','icon.png'])))});
addEventListener('activate',e=>e.waitUntil(clients.claim()));
addEventListener('fetch',e=>{
 const u=new URL(e.request.url);
 if(e.request.method!=='GET'||u.origin!==location.origin)return;
 const saved=()=>caches.match(e.request,{ignoreSearch:true});
 e.respondWith((async()=>{
  const net=fetch(e.request.url,{cache:'no-cache'}).then(async r=>{if(r.ok)await (await caches.open(NAME)).put(u.origin+u.pathname,r.clone());return r});
  const slow=new Promise(r=>setTimeout(r,4000)).then(saved);
  try{return await Promise.race([net,slow.then(r=>r||net)])}catch{return await saved()||Response.error()}
 })());
});
