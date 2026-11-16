// Offline support for the installed web app. On install, every file the app needs (listed in
// precache.json by the build) is cached, so it opens and works with no connection, including
// screens not visited yet. Pages are fetched fresh when online; other files come from the cache.
// A new build has a new version, and its cache replaces the old one.

const PREFIX = 'meebi-';
let current = PREFIX + 'boot';

async function precache() {
  try {
    const res = await fetch('./precache.json', { cache: 'no-store' });
    const { version, files } = await res.json();
    current = PREFIX + version;
    const cache = await caches.open(current);
    // one by one, so a single missing file does not stop the rest
    await Promise.all(['./', './index.html', ...files].map(f => cache.add(new Request(f, { cache: 'reload' })).catch(() => undefined)));
    return current;
  } catch {
    const cache = await caches.open(current);
    await cache.addAll(['./', './index.html', './manifest.webmanifest', './icon.svg']).catch(() => undefined);
    return current;
  }
}

self.addEventListener('install', e => { e.waitUntil(precache().then(() => self.skipWaiting())); });

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    try {
      const r = await fetch('./precache.json', { cache: 'no-store' });
      current = PREFIX + (await r.json()).version;
      // older versions go, but the one before this stays: a page opened before the update still
      // asks for its own files (an add-on, a dialog loaded on first use), which the server no longer has.
      // Offline, nothing is deleted.
      const old = (await caches.keys()).filter(k => k.startsWith(PREFIX) && k !== current);
      const keep = old.filter(k => k !== PREFIX + 'boot').slice(-1);
      await Promise.all(old.filter(k => !keep.includes(k)).map(k => caches.delete(k)));
    } catch { /* offline: keep what is cached */ }
    await self.clients.claim();
  })());
});

// a restarted worker finds its cache again
caches.keys().then(keys => { const k = keys.filter(x => x.startsWith(PREFIX)); if (k.length) current = k[k.length - 1]; });

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  const sameOrigin = url.origin === self.location.origin;
  const font = /fonts\.(googleapis|gstatic)\.com$/.test(url.hostname);
  if ((!sameOrigin && !font) || url.pathname.startsWith('/api/') || url.pathname.startsWith('/_vercel/') || url.pathname.endsWith('/precache.json')) return;
  // the about and feature pages, sitemap and robots file are plain pages for people and search
  // engines, not the app; caching one as the app's index.html would open it instead of the app
  if (/^\/(about|privacy|terms|features)(\/|\.html|$)/.test(url.pathname) || /^\/(sitemap\.xml|robots\.txt)$/.test(url.pathname)) return;
  if (req.mode === 'navigate') {
    e.respondWith(fetch(req).then(res => { const copy = res.clone(); caches.open(current).then(c => c.put('./index.html', copy)); return res; }).catch(() => caches.match('./index.html', { ignoreSearch: true })));
    return;
  }
  e.respondWith(caches.match(req, { ignoreSearch: true }).then(hit => hit || fetch(req).then(res => {
    if (res.ok || res.type === 'opaque') { const copy = res.clone(); caches.open(current).then(c => c.put(req, copy)); }
    return res;
  })));
});
