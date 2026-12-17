/* Service worker do painel Frota KM (npe-frotakm): deixa o site instalável (PWA) e abrindo sem internet.
   Página e dados: rede primeiro (sempre a versão mais nova), cópia guardada só se estiver offline.
   Ícones, logos e bibliotecas: cópia guardada primeiro. A API do GitHub nunca passa por aqui. */
const VERSAO='npe-frotakm-1.24.0';
const BASE=['./','index.html','dados.json','manifest.webmanifest','icons/favicon.svg','icons/pwa-192.png','icons/icon-512.png','icons/maskable-512.png','icons/velocimetro-branco.svg','imagens/npelogob.png','imagens/valelogob.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(VERSAO).then(c=>c.addAll(BASE)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k.startsWith('npe-frotakm-')&&k!==VERSAO).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{const r=e.request;if(r.method!=='GET')return;const u=new URL(r.url);
 if(u.hostname==='api.github.com')return;
 const local=u.origin===location.origin;
 const dinamico=local&&(r.mode==='navigate'||/\.(html|json)$/.test(u.pathname)||u.pathname.endsWith('/'));
 if(dinamico||r.cache==='no-store'){ // rede primeiro
  e.respondWith(fetch(r).then(res=>{if(res.ok&&!u.search){const cp=res.clone();caches.open(VERSAO).then(c=>c.put(r,cp))}return res})
   .catch(()=>caches.match(r,{ignoreSearch:true}).then(m=>m||(r.mode==='navigate'?caches.match('index.html'):Response.error()))));return}
 if(local||u.hostname==='cdnjs.cloudflare.com'||u.hostname.endsWith('gstatic.com')||u.hostname==='fonts.googleapis.com'){ // cópia guardada primeiro
  e.respondWith(caches.match(r).then(m=>m||fetch(r).then(res=>{if(res.ok||res.type==='opaque'){const cp=res.clone();caches.open(VERSAO).then(c=>c.put(r,cp))}return res})))}});
