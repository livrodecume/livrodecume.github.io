/* Livro de Cume — service worker: guarda o app no aparelho para funcionar sem internet.
   Os registros do usuário ficam no IndexedDB do navegador, não aqui.
   Para publicar uma atualização, aumente VERSION: o app avisa "Nova versão disponível". */
const VERSION = "livro-de-cume-v1.4.0";
const ASSETS = [
  "./",
  "./index.html",
  "./manifest.webmanifest",
  "./modelos/livro-de-cume-modelo.xlsx",
  "./icons/icon.svg",
  "./icons/icon-192.png",
  "./icons/icon-512.png",
  "./icons/apple-touch-icon.png"
];

self.addEventListener("install", (e) => {
  // cache: "reload" baixa do site, sem reaproveitar a cópia que o navegador guarda por alguns minutos.
  // Na primeira instalação ativa direto; nas atualizações espera o usuário tocar em "Atualizar agora".
  e.waitUntil(
    caches.open(VERSION).then((c) => c.addAll(ASSETS.map((u) => new Request(u, { cache: "reload" })))).then(async () => {
      const keys = await caches.keys();
      if (!keys.some((k) => k !== VERSION && k.startsWith("livro-de-cume-"))) self.skipWaiting();
    })
  );
});

self.addEventListener("message", (e) => {
  if (e.data === "skipWaiting") self.skipWaiting();
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== VERSION).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// Tudo sai do cache primeiro: o app abre na hora, mesmo com sinal fraco na montanha.
self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;
  if (req.mode === "navigate") {
    e.respondWith(caches.match("./index.html").then((hit) => hit || fetch(req)));
    return;
  }
  e.respondWith(caches.match(req, { ignoreSearch: true }).then((hit) => hit || fetch(req)));
});
