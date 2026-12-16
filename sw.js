// KAT4BET 2027 — guarda o app no celular pra abrir rápido
const V = "kat4bet-v83";
const PRE = ["./", "manifest.webmanifest", "js/qrcode.min.js", "icon-192.png", "icon-512.png",
  "img/vice/logo.webp", "img/vice/joia.webp", "img/vice/apertado.webp", "img/vice/carimbo.webp", "img/vice/carimbo_a.webp", "img/vice/carimbo_b.webp", "img/vice/ceo.webp", "img/vice/dados_a.webp", "img/vice/dados_b.webp",
  "img/fundo/ceu.webp", "img/fundo/cidade.webp", "img/fundo/chao.webp", "img/fundo/coqueiros.webp?v=3",
  "img/fx/trevo.svg", "img/fx/banca.webp", "img/fx/pac_galo.webp", "img/fx/pac_gato_preto.webp", "img/fx/pac_elefante.webp", "img/fx/pac_burro.webp", "img/fx/nota_1.webp", "img/fx/nota_2.webp", "img/fx/nota_3.webp",
  "img/fx/brilho_1.webp", "img/fx/brilho_2.webp", "img/fx/brilho_3.webp", "img/fx/brilho_4.webp", "img/fx/combo.webp",
  "img/fx/nivel_1.webp", "img/fx/nivel_2.webp", "img/fx/nivel_3.webp", "img/fx/nivel_4.webp", "img/fx/nivel_5.webp", "img/fx/nivel_6.webp", "img/fx/nivel_7.webp","img/fx/nivel_8.webp","img/fx/nivel_9.webp","img/fx/nivel_10.webp","img/fx/bt_esq.webp","img/fx/bt_dir.webp","img/fx/pato_1.webp","img/fx/pato_2.webp", "img/fx/premio.webp"];
self.addEventListener("install", e => { e.waitUntil(caches.open(V).then(c => c.addAll(PRE.map(u => new Request(u, { cache: "reload" }))) /* busca do servidor, sem o cache do navegador */).then(() => self.skipWaiting())); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== V).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener("fetch", e => {
  const r = e.request; if (r.method !== "GET") return;
  const u = new URL(r.url);
  if (u.origin !== location.origin && !/fonts\.(googleapis|gstatic)/.test(u.host)) return; // planilha etc.: sempre direto
  if (r.mode === "navigate") { // página: sempre a versão nova; sem internet, a guardada
    e.respondWith(fetch(r, { cache: "no-cache" }).then(x => { const c = x.clone(); caches.open(V).then(k => k.put("./", c)); return x; }).catch(() => caches.match("./")));
    return;
  }
  // imagens e fontes: rápido do cache, atualiza por trás
  e.respondWith(caches.match(r).then(m => { const f = fetch(r).then(x => { if (x.ok) { const c = x.clone(); caches.open(V).then(k => k.put(r, c)); } return x; }).catch(() => m); return m || f; }));
});
