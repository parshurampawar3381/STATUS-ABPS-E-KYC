/* ABPS / E-KYC install-पृष्ठाचा service worker.
   - फक्त या पृष्ठाच्या स्वतःच्या फाईल्स हाताळतो; Apps Script अॅपचा डेटा कधीही cache करत नाही.
   - नेहमी आधी इंटरनेटवरून ताजी फाईल घेतो (त्यामुळे config.js बदलला की लगेच लागू होतो); इंटरनेट नसेल तेव्हाच cache वापरतो. */
const CACHE = 'abps-shell-v2';
const SHELL = ['./', './index.html', './config.js', './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png', './icons/favicon-48.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return;
  e.respondWith(
    fetch(req, { cache: 'no-cache' }).then(r => { if (r.ok) { const c = r.clone(); caches.open(CACHE).then(x => x.put(req, c)); } return r; })
      .catch(() => caches.match(req).then(hit => hit || (req.mode === 'navigate' ? caches.match('./index.html') : Response.error())))
  );
});
