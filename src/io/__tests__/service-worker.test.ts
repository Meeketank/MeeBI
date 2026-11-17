// QA release blocker (P1, offline updates): the offline cache must keep the last working version
// until a new one has every file, and only successful answers may be cached. public/sw.js is run
// here in a simulated service worker (its own caches, network and events), through a deployment
// update that is cut short, a restart with no connection, and the update finishing later.

import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

const ORIGIN = 'https://meebi.example';
const SRC = readFileSync(process.env.SW_FILE || resolve(__dirname, '../../../public/sw.js'), 'utf8');
const abs = (u: string) => new URL(u, `${ORIGIN}/`).href;
const noSearch = (u: string) => { const x = new URL(u); x.search = ''; return x.href; };

/** A browser's cache storage, shared by every worker run on the same "device". */
const netHook: { fetch?: (u: string) => Promise<Response> } = {};
function cacheStorage() {
  const stores = new Map<string, Map<string, Response>>();
  const open = async (name: string) => {
    if (!stores.has(name)) stores.set(name, new Map());
    const m = stores.get(name)!;
    const key = (r: string | Request) => (typeof r === 'string' ? abs(r) : r.url);
    return {
      async match(r: string | Request, o?: { ignoreSearch?: boolean }) {
        const k = key(r);
        const hit = m.get(k) ?? (o?.ignoreSearch ? [...m.entries()].find(([x]) => noSearch(x) === noSearch(k))?.[1] : undefined);
        return hit?.clone();
      },
      async put(r: string | Request, res: Response) { m.set(key(r), res.clone()); },
      // what the browser's add() does (used by the earlier worker): fetch, and refuse a failed answer
      async add(r: string | Request) { const res = await netHook.fetch!(key(r)); if (!res.ok) throw new TypeError(`bad status ${res.status}`); m.set(key(r), res); },
      async addAll(rs: (string | Request)[]) { for (const r of rs) await this.add(r); },
    };
  };
  return {
    stores,
    api: { open, keys: async () => [...stores.keys()], delete: async (n: string) => stores.delete(n), match: async () => undefined },
  };
}

/** The deployed site: a version's files, and switches to break the network. */
function site() {
  const files = new Map<string, () => Response>();
  const net = { online: true, failOn: null as string | null, calls: [] as string[] };
  const deploy = (version: string, names: string[]) => {
    files.clear();
    files.set(abs('./precache.json'), () => Response.json({ version, files: names.map(n => `./${n}`) }));
    files.set(abs('./'), () => new Response(`<html>${version}</html>`, { headers: { 'content-type': 'text/html' } }));
    for (const n of names) files.set(abs(`./${n}`), () => new Response(`${version}:${n}`));
  };
  const fetchFn = async (input: string | Request) => {
    const url = typeof input === 'string' ? abs(input) : input.url;
    net.calls.push(url);
    if (!net.online) throw new TypeError('Failed to fetch');
    if (net.failOn && url.endsWith(net.failOn)) throw new TypeError('connection reset');
    const f = files.get(noSearch(url)) ?? (new URL(url).pathname.startsWith('/assets/') ? undefined : files.get(abs('./')));
    return f ? f() : new Response('Not found', { status: 404 });
  };
  netHook.fetch = fetchFn;
  return { deploy, net, fetchFn, files };
}

/** One run of the worker script (a new worker each install, or after the browser restarts it). */
function worker(caches: ReturnType<typeof cacheStorage>['api'], net: ReturnType<typeof site>['fetchFn']) {
  const handlers: Record<string, (e: unknown) => void> = {};
  class Req extends Request { constructor(u: string | Request, o?: RequestInit) { super(typeof u === 'string' ? abs(u) : u, o); } }
  const self = {
    location: new URL(`${ORIGIN}/sw.js`),
    addEventListener: (t: string, h: (e: unknown) => void) => { handlers[t] = h; },
    skipWaiting: async () => undefined,
    clients: { claim: async () => undefined },
  };
  new Function('self', 'caches', 'fetch', 'Request', 'Response', SRC)(self, caches, net, Req, Response);
  const run = async (type: string) => {
    let p: Promise<unknown> = Promise.resolve();
    handlers[type]({ waitUntil: (x: Promise<unknown>) => { p = x; } });
    return p;
  };
  const waits: Promise<unknown>[] = [];
  const get = async (path: string, mode: 'navigate' | 'no-cors' = 'no-cors') => {
    let out: Promise<Response> | undefined;
    const request = { method: 'GET', url: abs(path), mode };
    handlers.fetch({ request, respondWith: (r: Promise<Response>) => { out = r; }, waitUntil: (p: Promise<unknown>) => { waits.push(p); } });
    if (!out) return net(abs(path));
    return out;
  };
  /** the work the worker kept going after answering (a background update) */
  const settle = async () => { while (waits.length) await Promise.allSettled(waits.splice(0)); };
  return { install: () => run('install'), activate: () => run('activate'), get, settle };
}

const V1 = ['assets/app-v1.js', 'assets/app-v1.css', 'manifest.webmanifest'];
const V2 = ['assets/app-v2.js', 'assets/app-v2.css', 'manifest.webmanifest'];

async function installed(caches: ReturnType<typeof cacheStorage>['api'], s: ReturnType<typeof site>) {
  const w = worker(caches, s.fetchFn);
  await w.install();
  await w.activate();
  return w;
}

describe('offline cache through a deployment update', () => {
  it('an update cut short keeps the last working version; offline the app still opens; the update completes later', async () => {
    const { api } = cacheStorage();
    const s = site();
    s.deploy('v1', V1);
    await installed(api, s);

    // a new deployment; the connection drops while its files download
    s.deploy('v2', V2);
    s.net.failOn = 'app-v2.css';
    const w2 = worker(api, s.fetchFn);
    await expect(w2.install()).rejects.toThrow(/connection reset/);
    // no half-finished version is left behind
    expect((await api.keys()).filter(k => k.startsWith('meebi-v'))).toEqual(['meebi-v1']);

    // the browser restarts the worker with no connection at all: the old version opens and works
    s.net.online = false;
    const offline = worker(api, s.fetchFn);
    const page = await offline.get('/', 'navigate');
    expect(await page.text()).toBe('<html>v1</html>');
    expect(await (await offline.get('/recents', 'navigate')).text()).toBe('<html>v1</html>');
    expect(await (await offline.get('/assets/app-v1.js')).text()).toBe('v1:assets/app-v1.js');

    // back online: the next try installs the new version in full
    s.net.online = true; s.net.failOn = null;
    const w3 = await installed(api, s);
    expect(await (await w3.get('/assets/app-v2.css')).text()).toBe('v2:assets/app-v2.css');
    s.net.online = false;
    const after = worker(api, s.fetchFn);
    expect(await (await after.get('/', 'navigate')).text()).toBe('<html>v2</html>');
    // the previous complete version stays for a page still open on it
    expect(await (await after.get('/assets/app-v1.js')).text()).toBe('v1:assets/app-v1.js');
  });

  it('a file the server answers with an error fails the install instead of being cached', async () => {
    const { api } = cacheStorage();
    const s = site();
    s.deploy('v1', V1);
    await installed(api, s);
    s.deploy('v2', V2);
    s.files.delete(new URL('./assets/app-v2.js', `${ORIGIN}/`).href);
    await expect(worker(api, s.fetchFn).install()).rejects.toThrow(/404/);
    s.net.online = false;
    expect(await (await worker(api, s.fetchFn).get('/', 'navigate')).text()).toBe('<html>v1</html>');
  });

  it('caches successful answers only: an error page never replaces the start page or a file', async () => {
    const { api, stores } = cacheStorage();
    const s = site();
    s.deploy('v1', V1);
    const w = await installed(api, s);
    // the server has a bad moment: the page answers 500, a new file 404
    s.files.set(new URL('./', `${ORIGIN}/`).href, () => new Response('oops', { status: 500 }));
    const nav = await w.get('/', 'navigate');
    expect(await nav.text()).toBe('<html>v1</html>');   // the working start page, not the error
    const missing = await w.get('/assets/later.js');
    expect(missing.status).toBe(404);
    await new Promise(r => setTimeout(r, 0));
    expect([...stores.get('meebi-v1')!.keys()].some(k => k.endsWith('later.js'))).toBe(false);
    // a fresh page online is served but not written over the cached start page
    s.files.set(new URL('./', `${ORIGIN}/`).href, () => new Response('<html>v9 page</html>'));
    expect(await (await w.get('/', 'navigate')).text()).toBe('<html>v9 page</html>');
    s.net.online = false;
    expect(await (await worker(api, s.fetchFn).get('/', 'navigate')).text()).toBe('<html>v1</html>');
  });

  it('a worker restarted between install and activate still switches to the new version', async () => {
    const { api } = cacheStorage();
    const s = site();
    s.deploy('v1', V1);
    await installed(api, s);
    s.deploy('v2', V2);
    await worker(api, s.fetchFn).install();
    await worker(api, s.fetchFn).activate();   // a new run of the script: nothing in memory
    s.net.online = false;
    expect(await (await worker(api, s.fetchFn).get('/', 'navigate')).text()).toBe('<html>v2</html>');
  });
});

// QA (offline update, confirmed in simulation): a release whose sw.js stayed byte-for-byte the same
// installs no new worker, so the new precache.json was never downloaded and the old app kept
// opening offline. The build now stamps the release version into sw.js, and the running worker
// also picks up a new precache.json version itself, switching only once it has every file.
describe('a release that leaves the worker script unchanged', () => {
  it('reaches the offline copy: online, the new version is downloaded in full; offline, the updated app opens', async () => {
    const { api } = cacheStorage();
    const s = site();
    s.deploy('v1', V1);
    const w = await installed(api, s);
    // an HTML-only release: same sw.js, so the browser runs no install event
    s.deploy('v2', V1);
    expect(await (await w.get('/', 'navigate')).text()).toBe('<html>v2</html>');
    await w.settle();
    s.net.online = false;
    const offline = worker(api, s.fetchFn);
    expect(await (await offline.get('/', 'navigate')).text()).toBe('<html>v2</html>');
    expect(await (await offline.get('/assets/app-v1.js')).text()).toBe('v2:assets/app-v1.js');
  });

  it('an interrupted background update keeps the last working version, and a later visit finishes it', async () => {
    const { api } = cacheStorage();
    const s = site();
    s.deploy('v1', V1);
    const w = await installed(api, s);
    s.deploy('v2', V2);
    s.net.failOn = 'app-v2.css';
    await w.get('/', 'navigate');
    await w.settle();
    expect((await api.keys()).filter(k => k.startsWith('meebi-v'))).toEqual(['meebi-v1']);
    s.net.online = false;
    expect(await (await worker(api, s.fetchFn).get('/', 'navigate')).text()).toBe('<html>v1</html>');
    expect(await (await worker(api, s.fetchFn).get('/assets/app-v1.js')).text()).toBe('v1:assets/app-v1.js');
    // the connection is back: the next visit (a new worker run) completes it
    s.net.online = true; s.net.failOn = null;
    const later = worker(api, s.fetchFn);
    await later.get('/', 'navigate');
    await later.settle();
    s.net.online = false;
    const after = worker(api, s.fetchFn);
    expect(await (await after.get('/', 'navigate')).text()).toBe('<html>v2</html>');
    expect(await (await after.get('/assets/app-v1.js')).text()).toBe('v1:assets/app-v1.js');   // the previous version stays too
  });

  it('the build stamps each release version into sw.js, so the browser installs a new worker', async () => {
    // @ts-expect-error plain JS build script
    const { stampWorker } = await import('../../../scripts/precache.mjs');
    const a = stampWorker(SRC, 'aaaa1111'), b = stampWorker(SRC, 'bbbb2222');
    expect(a).not.toBe(SRC);
    expect(a).not.toBe(b);
    expect(a).toContain("const BUILD = 'aaaa1111';");
    expect(() => stampWorker('self.x = 1;', 'v')).toThrow(/BUILD/);
  });
});
