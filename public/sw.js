// Offline support for the installed web app. On install, every file the app needs (listed in
// precache.json by the build) is cached, so it opens and works with no connection, including
// screens not visited yet. Pages are fetched fresh when online; other files come from the cache.
//
// Updates never leave the app broken offline:
// - A new version is installed only when every one of its files downloaded successfully. If the
//   update is cut short (the connection drops, a file is missing or the server answers with an
//   error), the install fails, the old version keeps running from its own complete cache, and the
//   browser tries the update again on a later visit.
// - Only successful answers are cached. An error page (404, 500) or a sign-in page from a captive
//   network never replaces a working file.
// - The cached start page is the one that came with the complete version, never a page fetched
//   later whose files might not be cached.
// - The previous complete version is kept next to the new one, so a page still open on the old
//   version can load its remaining files.

const PREFIX = 'meebi-';
const META = 'meebi-meta';
const DONE = './__meebi_complete__';
const CONCURRENCY = 6;

/** The complete version in use, kept in a small cache of its own so a restarted worker finds it. */
async function currentCache() {
  try {
    const hit = await (await caches.open(META)).match('./current');
    return hit ? await hit.text() : null;
  } catch { return null; }
}
async function setCurrent(name) {
  const meta = await caches.open(META);
  const prev = await currentCache();
  if (prev && prev !== name) await meta.put('./previous', new Response(prev));
  await meta.put('./current', new Response(name));
}
async function previousCache() {
  try { const hit = await (await caches.open(META)).match('./previous'); return hit ? await hit.text() : null; } catch { return null; }
}

/** Fetch every file into a new cache; throws (failing the install) when any one is not a success. */
async function precache() {
  const res = await fetch('./precache.json', { cache: 'no-store' });
  if (!res.ok) throw new Error(`precache.json: ${res.status}`);
  const { version, files } = await res.json();
  const name = PREFIX + version;
  const cache = await caches.open(name);
  if (await cache.match(DONE)) return name;   // this version is already complete here
  const list = ['./', ...files.filter(f => f !== './' && f !== './index.html')];
  let next = 0;
  const worker = async () => {
    while (next < list.length) {
      const url = list[next++];
      const r = await fetch(new Request(url, { cache: 'reload' }));
      if (!r.ok || r.type === 'opaqueredirect') throw new Error(`${url}: ${r.status}`);
      await cache.put(url, r);
    }
  };
  try {
    await Promise.all(Array.from({ length: CONCURRENCY }, worker));
    // the start page is stored under both names it is asked for
    const start = await cache.match('./');
    if (start) await cache.put('./index.html', start.clone());
    await cache.put(DONE, new Response(version));
  } catch (e) {
    // half a version is no use: drop it, so the next try starts clean
    await caches.delete(name);
    throw e;
  }
  return name;
}

let installed = null;
self.addEventListener('install', e => {
  e.waitUntil(precache().then(async name => {
    installed = name;
    await (await caches.open(META)).put('./pending', new Response(name));
    return self.skipWaiting();
  }));
});

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    let name = installed;
    if (!name) { const p = await (await caches.open(META)).match('./pending'); name = p ? await p.text() : null; }
    // first update from an earlier worker (no version notes yet): its newest cache counts as the previous version
    if (!(await currentCache())) {
      const older = (await caches.keys()).filter(k => k.startsWith(PREFIX) && k !== META && k !== name && k !== PREFIX + 'boot');
      if (older.length) await (await caches.open(META)).put('./current', new Response(older[older.length - 1]));
    }
    if (name && (await (await caches.open(name)).match(DONE))) await setCurrent(name);
    const keep = new Set([META, await currentCache(), await previousCache()].filter(Boolean));
    // anything else of MeeBI's goes: older versions, and any version that never finished
    const keys = await caches.keys();
    await Promise.all(keys.filter(k => k.startsWith(PREFIX) && !keep.has(k)).map(k => caches.delete(k)));
    await self.clients.claim();
  })());
});

/** A file from the complete versions only (current first). */
async function fromCache(req) {
  for (const name of [await currentCache(), await previousCache()]) {
    if (!name) continue;
    const hit = await (await caches.open(name)).match(req, { ignoreSearch: true });
    if (hit) return hit;
  }
  return undefined;
}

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
    // fresh when online; the cached start page of the complete version when offline or when the
    // server answers with an error. A fetched page is never written over the cached one.
    e.respondWith(fetch(req).then(async res => {
      if (res.ok) return res;
      return (await fromCache('./index.html')) || res;
    }, async () => (await fromCache('./index.html')) || Response.error()));
    return;
  }
  e.respondWith(fromCache(req).then(hit => hit || fetch(req).then(async res => {
    // only a successful answer is kept (a file used for the first time, such as Python's engine)
    if (res.ok && res.type !== 'opaque') {
      const name = await currentCache();
      if (name) { const copy = res.clone(); e.waitUntil?.(caches.open(name).then(c => c.put(req, copy)).catch(() => undefined)); }
    }
    return res;
  })));
});
