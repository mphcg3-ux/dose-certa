// Guarda o app no celular para abrir sem internet.
// Ao mudar qualquer arquivo do app, troque a VERSAO para os celulares baixarem de novo.
const VERSAO = "dose-certa-v1";
const ARQUIVOS = [
  "./", "index.html", "bulas.json", "manifest.webmanifest", "icone-180.png", "icone-192.png", "icone-512.png",
  "tesseract/tesseract.min.js", "tesseract/worker.min.js", "tesseract/tesseract-core-lstm.wasm.js",
  "tesseract/tesseract-core-simd-lstm.wasm.js", "tesseract/por.traineddata.gz",
];
self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(VERSAO).then((c) => c.addAll(ARQUIVOS)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== VERSAO && k !== "fontes").map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return; // gravações vão direto para a planilha
  const url = new URL(req.url);
  if (url.hostname.endsWith("script.google.com") || url.hostname.endsWith("googleusercontent.com")) return;
  if (url.hostname === "fonts.googleapis.com" || url.hostname === "fonts.gstatic.com") {
    e.respondWith(caches.open("fontes").then(async (c) => {
      const hit = await c.match(req);
      const rede = fetch(req).then((r) => { if (r.ok || r.type === "opaque") c.put(req, r.clone()); return r; }).catch(() => hit);
      return hit || rede;
    }));
    return;
  }
  if (url.origin !== self.location.origin) return;
  // Página: tenta a internet (pega versão nova), sem sinal usa a guardada
  if (req.mode === "navigate") {
    // sinal fraco: depois de 4 segundos abre a guardada
    const guardada = () => caches.match("index.html", { ignoreSearch: true });
    const rede = fetch(req).then((r) => { if (r.ok) { const cp = r.clone(); caches.open(VERSAO).then((c) => c.put("index.html", cp)); } return r; });
    e.respondWith(new Promise((ok) => {
      let feito = false;
      const usar = (r) => { if (!feito && r) { feito = true; ok(r); } };
      setTimeout(() => guardada().then(usar), 4000);
      rede.then(usar).catch(() => guardada().then((g) => usar(g || Response.error())));
    }));
    return;
  }
  // Demais arquivos: primeiro o guardado
  e.respondWith(caches.match(req, { ignoreSearch: true }).then((hit) => hit || fetch(req).then((r) => {
    if (r.ok) { const cp = r.clone(); caches.open(VERSAO).then((c) => c.put(req, cp)); }
    return r;
  })));
});
