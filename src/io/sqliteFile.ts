// Reads SQLite database files in the page, with no database engine: it walks the file's B-trees
// directly (the format is documented at sqlite.org/fileformat.html). Enough to list the tables
// and bring their rows into a query; the query editor's steps do the rest. Views need SQLite
// itself to run, so they are left to the desktop app. The file is only read, never changed.

import type { DbQueryResult } from './databases';

export interface SqliteTable { name: string; rootPage: number; sql: string; columns: { name: string; type: string; rowid: boolean }[]; withoutRowid: boolean }

const MAGIC = 'SQLite format 3\u0000';

export class SqliteFile {
  private view: DataView;
  readonly pageSize: number;
  private usable: number;
  private decoder: TextDecoder;

  constructor(private bytes: Uint8Array) {
    if (bytes.length < 100 || String.fromCharCode(...bytes.subarray(0, 16)) !== MAGIC) throw new Error('This is not a SQLite database file.');
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const ps = this.view.getUint16(16);
    this.pageSize = ps === 1 ? 65536 : ps;
    this.usable = this.pageSize - bytes[20];
    const enc = this.view.getUint32(56);
    this.decoder = new TextDecoder(enc === 2 ? 'utf-16le' : enc === 3 ? 'utf-16be' : 'utf-8');
  }

  private pageStart(n: number): number {
    const at = (n - 1) * this.pageSize;
    if (n < 1 || at >= this.bytes.length) throw new Error('The database file is damaged or was cut short.');
    return at;
  }

  private varint(p: number): [number, number] {
    let v = 0n;
    for (let i = 0; i < 9; i++) {
      const b = this.bytes[p + i];
      if (i === 8) { v = (v << 8n) | BigInt(b); return [Number(BigInt.asIntN(64, v)), 9]; }
      v = (v << 7n) | BigInt(b & 0x7f);
      if (!(b & 0x80)) return [Number(BigInt.asIntN(64, v)), i + 1];
    }
    return [Number(v), 9];
  }

  /** A cell's payload, following overflow pages when it didn't fit on its page. */
  private payload(p: number, size: number, index: boolean): Uint8Array {
    const U = this.usable;
    const X = index ? Math.floor(((U - 12) * 64) / 255) - 23 : U - 35;
    if (size <= X) return this.bytes.subarray(p, p + size);
    const M = Math.floor(((U - 12) * 32) / 255) - 23;
    const K = M + ((size - M) % (U - 4));
    const local = K <= X ? K : M;
    const out = new Uint8Array(size);
    out.set(this.bytes.subarray(p, p + local), 0);
    let got = local;
    let next = this.view.getUint32(p + local);
    let guard = 0;
    while (got < size && next) {
      if (++guard > 10_000_000) throw new Error('The database file is damaged (an overflow chain loops).');
      const at = this.pageStart(next);
      const n = Math.min(U - 4, size - got);
      out.set(this.bytes.subarray(at + 4, at + 4 + n), got);
      got += n;
      next = this.view.getUint32(at);
    }
    return out;
  }

  /** The values in one record. */
  private record(rec: Uint8Array): unknown[] {
    const v = new DataView(rec.buffer, rec.byteOffset, rec.byteLength);
    const vi = (p: number): [number, number] => {
      let x = 0;
      for (let i = 0; i < 9; i++) { const b = rec[p + i]; if (i === 8) return [x * 256 + b, 9]; x = x * 128 + (b & 0x7f); if (!(b & 0x80)) return [x, i + 1]; }
      return [x, 9];
    };
    const [hsize, hl] = vi(0);
    const types: number[] = [];
    for (let p = hl; p < hsize;) { const [t, l] = vi(p); types.push(t); p += l; }
    const out: unknown[] = [];
    let p = hsize;
    const int = (n: number) => {
      let x = BigInt.asIntN(8, BigInt(rec[p]));
      for (let i = 1; i < n; i++) x = (x << 8n) | BigInt(rec[p + i]);
      x = BigInt.asIntN(n * 8, x);
      p += n;
      const num = Number(x);
      return Number.isSafeInteger(num) ? num : x.toString();
    };
    for (const t of types) {
      if (t === 0) out.push(null);
      else if (t >= 1 && t <= 4) out.push(int(t));
      else if (t === 5) out.push(int(6));
      else if (t === 6) out.push(int(8));
      else if (t === 7) { out.push(v.getFloat64(p)); p += 8; }
      else if (t === 8) out.push(0);
      else if (t === 9) out.push(1);
      else if (t >= 12 && t % 2 === 0) { const n = (t - 12) / 2; out.push(hexBlob(rec.subarray(p, p + n))); p += n; }
      else if (t >= 13) { const n = (t - 13) / 2; out.push(this.decoder.decode(rec.subarray(p, p + n))); p += n; }
      else out.push(null);
    }
    return out;
  }

  /** Every row of a table B-tree, in rowid order: [rowid, values]. */
  *rows(rootPage: number): Generator<[number, unknown[]]> {
    const stack = [rootPage];
    let guard = 0;
    while (stack.length) {
      if (++guard > 50_000_000) throw new Error('The database file is damaged (a table loops).');
      const page = stack.pop()!;
      const start = this.pageStart(page);
      const h = start + (page === 1 ? 100 : 0);
      const type = this.bytes[h];
      const cells = this.view.getUint16(h + 3);
      if (type === 5) {
        // interior page: children in key order, then the right-most one
        const kids: number[] = [];
        for (let i = 0; i < cells; i++) kids.push(this.view.getUint32(start + this.view.getUint16(h + 12 + i * 2)));
        kids.push(this.view.getUint32(h + 8));
        for (let i = kids.length - 1; i >= 0; i--) stack.push(kids[i]);
      } else if (type === 13) {
        for (let i = 0; i < cells; i++) {
          let p = start + this.view.getUint16(h + 8 + i * 2);
          const [size, l1] = this.varint(p); p += l1;
          const [rowid, l2] = this.varint(p); p += l2;
          yield [rowid, this.record(this.payload(p, size, false))];
        }
      } else throw new Error('The database file is damaged (unexpected page type).');
    }
  }

  /** The tables in the file, with their columns (from each CREATE TABLE statement). */
  tables(): SqliteTable[] {
    const out: SqliteTable[] = [];
    for (const [, r] of this.rows(1)) {
      const [type, name, , root, sql] = r as [string, string, string, number, string];
      if (type !== 'table' || typeof name !== 'string' || name.startsWith('sqlite_') || !root) continue;
      const def = parseCreateTable(String(sql ?? ''));
      out.push({ name, rootPage: Number(root), sql: String(sql ?? ''), columns: def.columns, withoutRowid: def.withoutRowid });
    }
    return out;
  }

  /** A table's rows in the shape the database connectors use, so numbers and dates are typed the same way. */
  read(table: string, limit = Infinity): DbQueryResult {
    const t = this.tables().find(x => x.name.toLowerCase() === table.toLowerCase());
    if (!t) throw new Error(`The table ${table} is not in this database.`);
    if (t.withoutRowid) throw new Error(`${t.name} is a WITHOUT ROWID table, which the browser can't read. Open it in the MeeBI desktop app.`);
    const rows: unknown[][] = [];
    let width = t.columns.length;
    for (const [rowid, vals] of this.rows(t.rootPage)) {
      if (rows.length >= limit) return { columns: cols(t, width), rows, truncated: true };
      // a column added later (ALTER TABLE) is missing from older rows; the rowid alias is stored as NULL
      const row = t.columns.length ? t.columns.map((c, i) => (c.rowid ? rowid : vals[i] ?? null)) : vals;
      if (!t.columns.length) width = Math.max(width, vals.length);
      rows.push(row);
    }
    return { columns: cols(t, width), rows };
  }
}

const cols = (t: SqliteTable, width: number) => (t.columns.length ? t.columns.map(c => ({ name: c.name, type: c.type })) : Array.from({ length: width }, (_, i) => ({ name: `Column${i + 1}`, type: '' })));

function hexBlob(b: Uint8Array): string {
  let s = '0x';
  for (const x of b.subarray(0, 256)) s += x.toString(16).padStart(2, '0').toUpperCase();
  return b.length > 256 ? s + '...' : s;
}

/** Split on commas that are not inside brackets or quotes. */
function splitTop(s: string): string[] {
  const out: string[] = [];
  let depth = 0, q = '', cur = '';
  for (const c of s) {
    if (q) { cur += c; if (c === q) q = ''; continue; }
    if (c === '"' || c === "'" || c === '`') { q = c; cur += c; continue; }
    if (c === '[') { q = ']'; cur += c; continue; }
    if (c === '(') depth++;
    if (c === ')') depth--;
    if (c === ',' && depth === 0) { out.push(cur); cur = ''; continue; }
    cur += c;
  }
  if (cur.trim()) out.push(cur);
  return out;
}

const CONSTRAINT = /^(constraint|primary|unique|check|foreign)\b/i;
const COL_STOP = /^(constraint|primary|not|null|unique|check|default|collate|references|generated|as)$/i;

/** Column names and declared types from a CREATE TABLE statement. */
export function parseCreateTable(sql: string): { columns: { name: string; type: string; rowid: boolean }[]; withoutRowid: boolean } {
  const open = sql.indexOf('(');
  const close = sql.lastIndexOf(')');
  if (open < 0 || close < open) return { columns: [], withoutRowid: false };
  const withoutRowid = /without\s+rowid/i.test(sql.slice(close));
  const columns: { name: string; type: string; rowid: boolean }[] = [];
  let tablePk: string | null = null;
  for (const part of splitTop(sql.slice(open + 1, close))) {
    const t = part.trim().replace(/\s*--[^\n]*$/gm, '');
    const pk = /^(?:constraint\s+\S+\s+)?primary\s+key\s*\(\s*["`[]?([^,"`\])]+?)["`\]]?\s*(?:asc)?\s*\)/i.exec(t);
    if (pk) tablePk = pk[1];
    if (!t || CONSTRAINT.test(t)) continue;
    const m = /^("(?:[^"]|"")*"|\[[^\]]*\]|`(?:[^`]|``)*`|'(?:[^']|'')*'|[^\s(]+)\s*([\s\S]*)$/.exec(t);
    if (!m) continue;
    const raw = m[1];
    const name = /^["`']/.test(raw) ? raw.slice(1, -1).replace(/""|``|''/g, x => x[0]) : raw.startsWith('[') ? raw.slice(1, -1) : raw;
    const words: string[] = [];
    for (const w of m[2].split(/\s+/).filter(Boolean)) { if (COL_STOP.test(w)) break; words.push(w); }
    const type = words.join(' ').replace(/\s*\(\s*/g, '(').replace(/\s*\)/g, ')');
    const rowid = /^integer$/i.test(type) && /\bprimary\s+key\b/i.test(m[2]) && !/\bdesc\b/i.test(m[2]);
    columns.push({ name, type, rowid });
  }
  // PRIMARY KEY (id) written after the columns makes an INTEGER id the rowid too
  const alias = tablePk && columns.find(c => c.name.toLowerCase() === tablePk!.toLowerCase() && /^integer$/i.test(c.type));
  if (alias) alias.rowid = true;
  return { columns, withoutRowid };
}
