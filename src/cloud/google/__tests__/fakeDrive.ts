// A small in-memory Google Drive for tests: one file with a real version history, per-person
// access, and a hook to make another person's save land at an exact moment (the race QA found).
// It answers the same URLs driveApi.ts calls.

import { MEEBI_MIME } from '../config';

export interface FakeRevision { id: string; bytes: Uint8Array; user: string; keepForever: boolean; modifiedTime: string }
export interface FakeFile { id: string; name: string; revisions: FakeRevision[]; version: number; roles: Record<string, 'writer' | 'reader' | 'none'> }

const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
const err = (status: number, reason: string, message: string) => json({ error: { code: status, message, errors: [{ reason }] } }, status);

export function createFakeDrive() {
  const files = new Map<string, FakeFile>();
  let revSeq = 1, fileSeq = 1, clock = Date.parse('2026-11-16T10:00:00Z');
  /** Runs once, just before the next upload by `user` is applied (another save "at the same moment"). */
  const beforeUpload = new Map<string, () => void>();
  const log: { user: string; method: string; url: string }[] = [];
  /** Revisions Drive's version list does not show yet (a list that lags behind the uploads). */
  const hiddenRevisions = new Set<string>();
  /** Answers a call instead of the simulated Drive when it returns a response (errors, failures). */
  const intercept: ((user: string, method: string, path: string, search: string) => Response | undefined)[] = [];

  const head = (f: FakeFile) => f.revisions[f.revisions.length - 1];
  const md5 = (b: Uint8Array) => { let h = 0; for (const x of b) h = (Math.imul(h, 31) + x) | 0; return (h >>> 0).toString(16); };
  function metaOf(f: FakeFile, user: string) {
    const h = head(f);
    return {
      id: f.id, name: f.name, mimeType: MEEBI_MIME, version: String(f.version), headRevisionId: h.id, md5Checksum: md5(h.bytes), modifiedTime: h.modifiedTime,
      capabilities: { canEdit: f.roles[user] === 'writer', canShare: f.roles[user] === 'writer' },
      lastModifyingUser: { displayName: h.user, emailAddress: `${h.user.toLowerCase()}@example.com`, me: h.user === user },
      appProperties: {},
    };
  }
  /** Writes a new version as `user` (what an upload does). */
  function write(f: FakeFile, user: string, bytes: Uint8Array) {
    clock += 1000;
    f.revisions.push({ id: `r${++revSeq}`, bytes, user, keepForever: false, modifiedTime: new Date(clock).toISOString() });
    f.version++;
  }
  function addFile(name: string, bytes: Uint8Array, owner: string): FakeFile {
    const f: FakeFile = { id: `file${fileSeq++}`, name, revisions: [{ id: `r${++revSeq}`, bytes, user: owner, keepForever: false, modifiedTime: new Date(clock).toISOString() }], version: 1, roles: { [owner]: 'writer' } };
    files.set(f.id, f);
    return f;
  }
  const bytesOf = async (body: unknown): Promise<Uint8Array> => (body instanceof Blob ? new Uint8Array(await body.arrayBuffer()) : typeof body === 'string' ? new TextEncoder().encode(body) : new Uint8Array());

  function fetchFor(user: string) {
    return async (input: string, init: RequestInit = {}): Promise<Response> => {
      await Promise.resolve();   // every call yields, so two people's calls interleave
      const method = init.method ?? 'GET';
      const url = new URL(input);
      log.push({ user, method, url: url.pathname + url.search });
      for (const i of intercept) { const r = i(user, method, url.pathname, url.search); if (r) return r; }
      const path = url.pathname;
      if (path.endsWith('/oauth2/v3/userinfo')) return json({ email: `${user.toLowerCase()}@example.com`, name: user });
      if (method === 'POST' && path === '/upload/drive/v3/files') {
        // multipart/related: a JSON part, then the file's bytes (kept byte for byte)
        const all = new Uint8Array(await (init.body as Blob).arrayBuffer());
        let bin = ''; for (const b of all) bin += String.fromCharCode(b);
        const parts = bin.split(/--meebi-[a-z0-9]+(?:--)?\r?\n?/).filter(x => x.trim());
        const meta = JSON.parse(parts[0].split('\r\n\r\n')[1]) as { name: string };
        const data = parts[1].slice(parts[1].indexOf('\r\n\r\n') + 4).replace(/\r\n$/, '');
        const body = Uint8Array.from(data, ch => ch.charCodeAt(0));
        const f = addFile(meta.name, body, user);
        return json({ ...metaOf(f, user), webViewLink: `https://drive.google.com/file/d/${f.id}/view` });
      }
      const m = /\/files\/([^/]+)(?:\/revisions(?:\/([^/]+))?)?$/.exec(path);
      const f = m ? files.get(decodeURIComponent(m[1])) : undefined;
      if (!m || !f || (f.roles[user] ?? 'none') === 'none') return err(404, 'notFound', 'File not found');
      const [, , revId] = m;
      const isRevs = path.includes('/revisions');
      if (isRevs && !revId) return json({ revisions: f.revisions.filter(r => !hiddenRevisions.has(r.id)).map(r => ({ id: r.id, modifiedTime: r.modifiedTime, keepForever: r.keepForever, lastModifyingUser: { displayName: r.user, emailAddress: `${r.user.toLowerCase()}@example.com`, me: r.user === user } })) });
      if (isRevs && revId) {
        const r = f.revisions.find(x => x.id === revId);
        if (!r) return err(404, 'notFound', 'Revision not found');
        if (method === 'PATCH') {
          if (f.roles[user] !== 'writer') return err(403, 'insufficientFilePermissions', 'The user does not have sufficient permissions for this file.');
          r.keepForever = JSON.parse(String(init.body)).keepForever === true; return json({ id: r.id });
        }
        return new Response(r.bytes.slice().buffer as ArrayBuffer, { status: 200 });
      }
      if (method === 'PATCH' && path.startsWith('/upload/')) {
        if (f.roles[user] !== 'writer') return err(403, 'insufficientFilePermissions', 'The user does not have sufficient permissions for this file.');
        const hook = beforeUpload.get(user);
        if (hook) { beforeUpload.delete(user); hook(); }
        write(f, user, await bytesOf(init.body));
        return json(metaOf(f, user));
      }
      if (method === 'PATCH') {
        if (f.roles[user] !== 'writer') return err(403, 'insufficientFilePermissions', 'The user does not have sufficient permissions for this file.');
        f.version++; return json({ id: f.id });
      }
      if (url.searchParams.get('alt') === 'media') return new Response(head(f).bytes.slice().buffer as ArrayBuffer, { status: 200 });
      return json(metaOf(f, user));
    };
  }

  return { files, addFile, write, fetchFor, beforeUpload, log, head, hiddenRevisions, intercept, err };
}
