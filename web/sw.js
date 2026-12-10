/* sw.js — guarda as telas no aparelho (abre rápido e como app) e troca de versão sozinho. */
const VERSAO = '__VERSAO__';
const CACHE = 'volei-' + VERSAO;
const ARQUIVOS = ['./', 'index.html', 'api.js', 'config.js', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch-icon.png'];

self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(ARQUIVOS.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // API: sempre rede
  e.respondWith(fetch(e.request, { cache: 'no-store' }).then(r => {
    if (r.ok) { const c = r.clone(); caches.open(CACHE).then(k => k.put(e.request.mode === 'navigate' ? 'index.html' : e.request, c)); }
    return r;
  }).catch(() => caches.match(e.request.mode === 'navigate' ? 'index.html' : e.request, { ignoreSearch: true })));
});
