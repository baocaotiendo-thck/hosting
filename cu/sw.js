// Service worker: cho phép "Cài đặt ứng dụng / Thêm vào màn hình chính" và mở được khi mất mạng.
// Luôn ưu tiên mạng; chỉ dùng bản lưu khi mất mạng, nên không bao giờ giữ giao diện cũ khi đang online.
// Đổi tên bộ nhớ đệm (C) mỗi lần phát hành để xóa bản lưu cũ.
const C='tiendo-sx-20261205cu';
const CORE=['./','index.html','styles.css','app.js','config.js','manifest.webmanifest','icon.svg','icon-192.png','favicon.ico'];
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(C).then(c=>c.addAll(CORE)).catch(()=>{}))});
// Bản đặt ở /cu/ (05/12/2026): chỉ xóa bộ nhớ đệm CŨ CỦA CHÍNH app này (tiền tố tiendo-sx-), KHÔNG xóa cache vỏ app v8 (tdsx-v8-shell-*) dùng chung nguồn.
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith('tiendo-sx-')&&x!==C).map(x=>caches.delete(x)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{
  const r=e.request;if(r.method!=='GET'||new URL(r.url).origin!==location.origin)return;
  e.respondWith(fetch(r).then(res=>{if(res.ok){const cp=res.clone();caches.open(C).then(c=>c.put(r,cp)).catch(()=>{})}return res})
    .catch(()=>caches.match(r).then(m=>m||caches.match(r,{ignoreSearch:true}))));
});
