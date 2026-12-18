/* 2 € monetos – service worker: veikia be interneto. Pakeitus failus, padidink VERSION. */
const VERSION = 'v10';
const SHELL = 'shell-' + VERSION, IMG = 'img-v1';
const FILES = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './icon-maskable.png', './apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(SHELL).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== SHELL && k !== IMG && !k.startsWith('fonts')).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  // Google Apps Script (duomenys) – visada iš tinklo, be talpyklos
  if (url.hostname.endsWith('google.com') || url.hostname.endsWith('googleusercontent.com')) return;
  // Puslapis: pirmiausia tinklas (kad gautum naujausią versiją), be ryšio – talpykla
  if (req.mode === 'navigate' || (url.origin === location.origin && FILES.some(f => url.pathname.endsWith(f.replace('./', '/')) || url.pathname.endsWith('/')))) {
    e.respondWith(fetch(req).then(res => { const copy = res.clone(); caches.open(SHELL).then(c => c.put(req, copy)); return res; })
      .catch(() => caches.match(req).then(r => r || caches.match('./index.html'))));
    return;
  }
  // Šriftai ir monetų nuotraukos – iš talpyklos, jei yra
  if (url.hostname.includes('fonts.g') || /\.(jpe?g|png|webp)$/i.test(url.pathname)) {
    const name = url.hostname.includes('fonts.g') ? 'fonts-v1' : IMG;
    e.respondWith(caches.open(name).then(c => c.match(req).then(hit => hit || fetch(req).then(res => { if (res.ok || res.type === 'opaque') c.put(req, res.clone()); return res; }))));
  }
});
