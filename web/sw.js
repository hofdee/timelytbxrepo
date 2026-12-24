/* TTW service worker: lets the pages open with no signal.
   - Pages: network first (so a new deploy shows up at once), cached copy if the network is slow/off.
   - Fonts, icons, libraries: served from cache and refreshed in the background.
   - NEVER touches the Apps Script servers: sheet reads/writes always go straight to the network. */
const CACHE = 'ttw-shell-v1';
const PAGES = ['/index.html', '/workshop_dashboard.html', '/workshop_finance.html', '/workshop_hr.html', '/workshop_import.html', '/pwa.js'];
const SKIP_HOSTS = ['script.google.com', 'script.googleusercontent.com', 'docs.google.com', 'drive.google.com'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(PAGES.map(u => c.add(u).catch(() => {})))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('ttw-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

function networkFirst(req, ms) {
  return new Promise(resolve => {
    let done = false;
    const fallback = () => caches.match(req, { ignoreSearch: true }).then(r => { if (r && !done) { done = true; resolve(r); } });
    const timer = setTimeout(fallback, ms);
    fetch(req).then(res => {
      clearTimeout(timer);
      if (res && res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
      if (!done) { done = true; resolve(res); }
    }).catch(() => { clearTimeout(timer); fallback().then(() => { if (!done) { done = true; resolve(Response.error()); } }); });
  });
}
function staleWhileRevalidate(req) {
  return caches.open(CACHE).then(c => c.match(req).then(hit => {
    const net = fetch(req).then(res => { if (res && (res.ok || res.type === 'opaque')) c.put(req, res.clone()); return res; }).catch(() => hit);
    return hit || net;
  }));
}

self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET') return;
  if (SKIP_HOSTS.some(h => url.hostname === h || url.hostname.endsWith('.' + h))) return;
  if (url.origin === self.location.origin) {
    if (url.pathname.startsWith('/demo')) return;                       // practice site manages itself
    if (req.mode === 'navigate' || url.pathname.endsWith('.html') || url.pathname === '/') {
      e.respondWith(networkFirst(req.mode === 'navigate' && url.pathname === '/' ? new Request('/index.html') : req, 4000));
      return;
    }
    if (url.pathname === '/sw.js') return;
    e.respondWith(staleWhileRevalidate(req));
    return;
  }
  if (/fonts\.(googleapis|gstatic)\.com|cdnjs\.cloudflare\.com/.test(url.hostname)) e.respondWith(staleWhileRevalidate(req));
});
