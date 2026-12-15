'use strict';
// Cache somente do aplicativo, nunca dos dados de trabalho, histórico ou chamadas de IA.
const CACHE='wordex-pwa-network-first-347';
const PREFIX='wordex-pwa-';
const ASSETS=['/wordex.html','/js/wordex-config.js','/manifest.webmanifest','/images/wordex-192.png','/images/wordex-512.png','/manifest.webmanifest?v=347','/images/wordex-192.png?v=347','/images/wordex-512.png?v=347'];
self.addEventListener('install',event=>{
    event.waitUntil((async()=>{
        const cache=await caches.open(CACHE);
        await cache.addAll(ASSETS.map(url=>new Request(url,{cache:'no-store'})));
        await self.skipWaiting();
    })());
});
self.addEventListener('activate',event=>{
    event.waitUntil((async()=>{
        for(const key of await caches.keys())if(key.startsWith(PREFIX)&&key!==CACHE)await caches.delete(key);
        await self.clients.claim();
    })());
});
self.addEventListener('fetch',event=>{
    const url=new URL(event.request.url);
    const requestedAsset=url.pathname+url.search;
    if(event.request.method!=='GET'||url.origin!==self.location.origin||(!ASSETS.includes(requestedAsset)&&requestedAsset!=='/'))return;
    const asset=requestedAsset==='/'?'/wordex.html':requestedAsset;
    event.respondWith((async()=>{
        // Não consultar o cache HTTP, nem mesmo para revalidar o HTML.
        // O cache do PWA é usado somente quando a rede não entrega o arquivo.
        let response;
        try{
            response=await fetch(event.request,{
                cache:'no-store',
                signal:AbortSignal.timeout(5000)
            });
            // Preserva o redirecionamento original de / para /wordex.html.
            if(url.pathname==='/'&&response.type==='opaqueredirect')return response;
            if(!response.ok||response.redirected)throw Error('Recurso indisponível');
            // Completar o download antes de decidir se a rede funcionou.
            const copy=response.clone();
            await copy.arrayBuffer();
        }catch{
            return await caches.match(asset,{cacheName:CACHE})||new Response('WORDEX ainda não está disponível offline.',{status:503,headers:{'Content-Type':'text/plain; charset=utf-8'}});
        }
        try{
            const cache=await caches.open(CACHE);
            await cache.put(asset,response.clone());
        }catch(e){console.warn('PWA: não foi possível atualizar o cache offline.',e);}
        return response;
    })());
});
