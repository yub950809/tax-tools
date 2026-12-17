/* 연말정산 모의계산기 서비스 워커: 오프라인에서도 열리게 저장 */
const CACHE='yearend-v2';
const SHELL=['/yearend','/%EB%8F%84%EA%B5%AC/%EC%97%B0%EB%A7%90%EC%A0%95%EC%82%B0%EB%AA%A8%EC%9D%98%EA%B3%84%EC%82%B0%EA%B8%B0/icon-192.png','/%EB%8F%84%EA%B5%AC/%EC%97%B0%EB%A7%90%EC%A0%95%EC%82%B0%EB%AA%A8%EC%9D%98%EA%B3%84%EC%82%B0%EA%B8%B0/icon-512.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(SHELL)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k.startsWith('yearend-')&&k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{
  const r=e.request; if(r.method!=='GET')return;
  const u=new URL(r.url);
  // 페이지: 새 버전을 먼저 받고, 안 되면 저장본
  if(r.mode==='navigate'){
    e.respondWith(fetch(r).then(res=>{const c=res.clone();caches.open(CACHE).then(x=>x.put('/yearend',c));return res}).catch(()=>caches.match('/yearend')));
    return;
  }
  // PDF 읽기 라이브러리·글꼴·아이콘: 저장본을 먼저 쓰고 뒤에서 갱신
  if(u.hostname==='cdnjs.cloudflare.com'||u.hostname.endsWith('fonts.googleapis.com')||u.hostname.endsWith('fonts.gstatic.com')||u.pathname.indexOf('/%EB%8F%84%EA%B5%AC/%EC%97%B0%EB%A7%90%EC%A0%95%EC%82%B0%EB%AA%A8%EC%9D%98%EA%B3%84%EC%82%B0%EA%B8%B0/')===0){
    e.respondWith(caches.open(CACHE).then(c=>c.match(r).then(hit=>{
      const net=fetch(r).then(res=>{if(res.ok||res.type==='opaque')c.put(r,res.clone());return res}).catch(()=>hit);
      return hit||net;
    })));
  }
});
