// The desktop app's data connectors, as the page sees them: window.meebiDesktop.db, .http and
// .folder (docs/desktop-data-bridge.md). Each call goes to a native command in
// src-tauri/src/data/. Only loaded inside the desktop app.

import type { DbBridge, DbQueryResult, DbTableInfo, FolderBridge, HttpBridge } from './databases';
import type { DbKind } from '../engine/queries';

type Invoke = <T>(command: string, args?: Record<string, unknown>) => Promise<T>;

/** Native errors arrive as plain strings; the page expects Error objects with a message. */
const call = <T>(invoke: Invoke, command: string, args?: Record<string, unknown>) =>
  invoke<T>(command, args).catch((e: unknown) => { throw e instanceof Error ? e : new Error(String(e)); });

/** Files from folder_read: u32 count, then per file u32 name length, name, u32 data length, data (little endian). */
export function unpackFiles(buf: ArrayBuffer | Uint8Array): { name: string; data: Uint8Array }[] {
  const bytes = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const dec = new TextDecoder();
  const out: { name: string; data: Uint8Array }[] = [];
  let p = 0;
  const u32 = () => { if (p + 4 > bytes.length) throw new Error('The folder data was cut short.'); const v = view.getUint32(p, true); p += 4; return v; };
  const take = (n: number) => { if (p + n > bytes.length) throw new Error('The folder data was cut short.'); const s = bytes.subarray(p, p + n); p += n; return s; };
  const count = bytes.length ? u32() : 0;
  for (let i = 0; i < count; i++) {
    const name = dec.decode(take(u32()));
    out.push({ name, data: take(u32()) });
  }
  return out;
}

export async function dataBridges(invoke: Invoke): Promise<{ db: DbBridge; http: HttpBridge; folder: FolderBridge }> {
  const kinds = await call<DbKind[]>(invoke, 'db_kinds').catch(() => [] as DbKind[]);
  const db: DbBridge = {
    kinds,
    test: (conn, password, remember) => call<{ version?: string | null }>(invoke, 'db_test', { conn, password: password ?? null, remember: remember ?? false }).then(r => ({ version: r.version ?? undefined })),
    listTables: (conn, password) => call<DbTableInfo[]>(invoke, 'db_list_tables', { conn, password: password ?? null }),
    query: (conn, sql, limit, password) => call<DbQueryResult>(invoke, 'db_query', { conn, sql, limit, password: password ?? null }),
    pickFile: () => call<string | null>(invoke, 'db_pick_file'),
    cancel: () => call<void>(invoke, 'db_cancel'),
  };
  const http: HttpBridge = {
    fetch: (url, init) => call(invoke, 'http_fetch', { url, method: init.method, headers: init.headers, body: init.body ?? null }),
  };
  const folder: FolderBridge = {
    pick: async () => {
      const path = await call<string | null>(invoke, 'folder_pick');
      return path ? { path, files: await folder.read(path) } : null;
    },
    read: async path => unpackFiles(await call<ArrayBuffer>(invoke, 'folder_read', { path })),
  };
  return { db, http, folder };
}
