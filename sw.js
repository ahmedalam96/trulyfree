/* TrulyFree service worker: makes the tools open and work without a connection. */
const V='tf-v4';
const CORE=['./','index.html','tools/pdf-toolkit.html','tools/ocr-scan-to-text.html','tools/invoice-maker.html','tools/resume-builder.html','tools/photo-studio.html','tools/data-compare.html','tools/qr-code-maker.html','lib/qr/qrcode.js',
 'manifest.webmanifest','icon-192.png','fonts/fonts.css','fonts/inter-latin-wght-normal.woff2','fonts/inter-latin-ext-wght-normal.woff2',
 'fonts/bricolage-grotesque-latin-wght-normal.woff2','fonts/bricolage-grotesque-latin-ext-wght-normal.woff2','fonts/jetbrains-mono-latin-wght-normal.woff2',
 'lib/pdf-lib.min.js','lib/pdf.min.js','lib/pdf.worker.min.js','lib/jszip.min.js','lib/jspdf.umd.min.js'];
const abs=u=>new URL(u,self.registration.scope).href;
self.addEventListener('install',e=>{
  e.waitUntil(caches.open(V).then(c=>Promise.all(CORE.map(u=>c.add(new Request(abs(u),{cache:'reload'})).catch(()=>{})))).then(()=>self.skipWaiting()));
});
self.addEventListener('activate',e=>{
  e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==V).map(k=>caches.delete(k)))).then(()=>self.clients.claim()));
});
self.addEventListener('fetch',e=>{
  const r=e.request;if(r.method!=='GET')return;
  const u=new URL(r.url),same=u.origin===location.origin;
  const tess=u.hostname==='cdn.jsdelivr.net'&&/tesseract/.test(u.pathname);
  if(!same&&!tess)return;
  const isPage=r.mode==='navigate'||/\.html?$/.test(u.pathname)||u.pathname.endsWith('/');
  if(isPage){
    e.respondWith(fetch(r).then(res=>{if(res.ok){const cp=res.clone();caches.open(V).then(c=>c.put(r,cp))}return res})
      .catch(()=>caches.match(r,{ignoreSearch:true}).then(m=>m||caches.match(abs('index.html')))));
    return;
  }
  e.respondWith(caches.match(r).then(m=>m||fetch(r).then(res=>{if(res.ok&&(same||res.type==='cors')){const cp=res.clone();caches.open(V).then(c=>c.put(r,cp))}return res})));
});
