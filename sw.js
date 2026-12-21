// Increment V for each release. Open clients are refreshed when the new worker activates.
const V = "ahs-v57";
const SHELL = ["./", "index.html", "manifest.json", "css/style.css", "css/modern.css",
  "js/config.js", "js/app.js", "js/reports.js", "js/extras.js",
  "assets/vendor/html2canvas.min.js", "assets/vendor/jspdf.umd.min.js", "assets/vendor/jspdf.plugin.autotable.min.js",
  "assets/images/school-logo.png", "assets/images/ahs-globe-logo.png", "assets/images/computer-system.png",
  "assets/images/icon-192.png", "assets/images/icon-512.png", "assets/images/apple-touch-icon.png", "assets/images/maskable-512.png"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(V).then(c => Promise.all(SHELL.map(u => c.add(new Request(u, {cache: "reload"})).catch(() => {})))).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil((async()=>{
    const keys=await caches.keys(),previous=keys.filter(x=>x.startsWith("ahs-v")&&x!==V);
    await Promise.all(keys.filter(x=>x.startsWith("ahs-v")&&x!==V).map(x=>caches.delete(x)));
    await self.clients.claim();
    if(!previous.length)return;
    const open=await self.clients.matchAll({type:"window",includeUncontrolled:true});
    await Promise.all(open.map(async client=>{
      const channel=new MessageChannel();
      const handled=await new Promise(resolve=>{
        const timer=setTimeout(()=>{channel.port1.close();resolve(false);},1000);
        channel.port1.onmessage=event=>{
          if(event.data!=="AHS_UPDATE_HANDLED")return;
          clearTimeout(timer);channel.port1.close();resolve(true);
        };
        client.postMessage({type:"AHS_UPDATE_ACTIVATED"},[channel.port2]);
      });
      if(!handled)await client.navigate(client.url);
    }));
  })());
});
self.addEventListener("fetch", e => {
  const r = e.request, u = new URL(r.url);
  if (r.method !== "GET" || u.origin !== location.origin) return;   // never touch the Apps Script API
  const page = r.mode === "navigate";
  e.respondWith(caches.open(V).then(async c => {
    const hit = await c.match(page ? "index.html" : r);
    if (hit) return hit;
    const res = await fetch(r);
    if (res.ok && !page) c.put(r, res.clone());
    return res;
  }));
});
