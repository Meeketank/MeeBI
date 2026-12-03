// Reads the data inside a .pbix: the DataModel is an Analysis Services backup holding a small SQLite file with
// the model (tables, columns, measures, relationships) and, for every column, the VertiPaq files that carry its
// values: a dictionary (distinct values), and a run-length / bit-packed list of which dictionary entry each row
// has. The formats are in Microsoft's open specification [MS-XLDM]; the dictionary pages use canonical Huffman.

import { SqliteFile } from './sqliteFile';
import { inflateDataModel, inflateXpress8 } from './pbixXpress';

export type PbixValue = string | number | boolean | null;

export interface PbixColumn { name: string; dataType: string; kind: 'data' | 'calculated'; expression?: string; formatString?: string; hidden?: boolean; summarizeBy?: string; sortByColumn?: string; displayFolder?: string; isKey?: boolean }
export interface PbixTable { name: string; hidden: boolean; dataCategory?: string; columns: PbixColumn[]; measures: { name: string; expression: string; formatString?: string; displayFolder?: string; description?: string }[]; rows: PbixValue[][]; truncated: boolean; isCalculatedTable: boolean }
export interface PbixRelationship { fromTable: string; fromColumn: string; toTable: string; toColumn: string; isActive: boolean; crossFilteringBehavior?: string; fromCardinality?: string; toCardinality?: string }
export interface PbixModel { tables: PbixTable[]; relationships: PbixRelationship[]; notes: string[] }

const u32 = (b: Uint8Array, p: number) => (b[p] | (b[p + 1] << 8) | (b[p + 2] << 16) | (b[p + 3] << 24)) >>> 0;
const u64 = (b: Uint8Array, p: number) => u32(b, p) + u32(b, p + 4) * 4294967296;
const s64 = (b: Uint8Array, p: number) => Number(new DataView(b.buffer, b.byteOffset + p, 8).getBigInt64(0, true));
const f64 = (b: Uint8Array, p: number) => new DataView(b.buffer, b.byteOffset + p, 8).getFloat64(0, true);
const s32 = (b: Uint8Array, p: number) => u32(b, p) | 0;

const utf16 = (b: Uint8Array) => new TextDecoder('utf-16le').decode(b).replace(/^﻿/, '');
const tag = (xml: string, name: string): string | undefined => {
  const m = new RegExp(`<${name}>([\\s\\S]*?)</${name}>`).exec(xml);
  return m ? m[1] : undefined;
};
const blocks = (xml: string, name: string): string[] => [...xml.matchAll(new RegExp(`<${name}>([\\s\\S]*?)</${name}>`, 'g'))].map(m => m[1]);

// ── the ABF container ────────────────────────────────────────────────────────

interface AbfFile { name: string; offset: number; size: number; sizeFromLog: number }
interface Abf { data: Uint8Array; files: Map<string, AbfFile>; errorCode: boolean; compressed: boolean }

function openAbf(data: Uint8Array): Abf {
  let hdr = utf16(data.subarray(72, 4096));
  hdr = hdr.replace(/\u0000+$/, '');
  const num = (x: string, t: string) => Number(tag(x, t) ?? 0);
  const errorCode = tag(hdr, 'ErrorCode') === 'true', compressed = tag(hdr, 'ApplyCompression') === 'true';
  const dirAt = num(hdr, 'm_cbOffsetHeader'), dirSize = num(hdr, 'DataSize');
  const dir = new TextDecoder().decode(data.subarray(dirAt, dirAt + dirSize));
  const entries = blocks(dir, 'BackupFile').map(b => ({ path: tag(b, 'Path') ?? '', size: num(b, 'Size'), offset: num(b, 'm_cbOffsetHeader') }));
  const byPath = new Map(entries.map(e => [e.path, e]));
  const log = entries[entries.length - 1];
  let logBytes = data.subarray(log.offset, log.offset + log.size);
  if (errorCode) logBytes = logBytes.subarray(0, logBytes.length - 4);
  const xml = utf16(logBytes);
  const groups = blocks(xml, 'FileGroup');
  const persistRoot = (tag(groups[1] ?? '', 'PersistLocationPath') ?? '') + '\\';
  const files = new Map<string, AbfFile>();
  for (const g of groups) for (const f of blocks(g, 'BackupFile')) {
    const storage = tag(f, 'StoragePath'), path = tag(f, 'Path') ?? '';
    const hit = storage ? byPath.get(storage) : undefined;
    if (!hit) continue;
    const rel = path.startsWith(persistRoot) ? path.slice(persistRoot.length) : path;
    const name = rel.split('\\').pop() ?? rel;
    files.set(name, { name, offset: hit.offset, size: hit.size, sizeFromLog: num(f, 'Size') });
  }
  return { data, files, errorCode, compressed };
}

function slice(abf: Abf, name: string): Uint8Array {
  const f = abf.files.get(name);
  if (!f) throw new Error(`The model file ${name} is missing.`);
  const raw = abf.data.subarray(f.offset, f.offset + f.size - (abf.errorCode ? 4 : 0));
  if (!abf.compressed) return raw;
  const out = inflateXpress8(raw, f.sizeFromLog);
  if (out.length !== f.sizeFromLog) throw new Error(`The model file ${name} did not unpack to its full size.`);
  return out;
}

// ── column storage ───────────────────────────────────────────────────────────

const NULL_ID = 2, FIRST_ID = 3;

interface SegMeta { records: number; minDataId: number; hasNulls: boolean; bitPackedCount: number; bitWidth: number }

function bitWidthOf(cc: number, sub: number): number {
  const w = (c: number) => (c >= 703031 && c <= 703040 ? c - 703030 : c === 703042 ? 12 : c === 703046 ? 16 : c === 703051 ? 21 : c === 703062 ? 32 : 0);
  return cc === 703066 ? w(sub) : w(cc);
}

/** The .idfmeta file: one entry per segment of one partition. */
function readIdfMeta(b: Uint8Array): SegMeta[] {
  let p = 6;
  const nSeg = u64(b, p); p += 8;
  const out: SegMeta[] = [];
  const readCs = (sub: boolean): { records: number; cc: number; sc: number; min: number; nulls: boolean; subRecords: number } => {
    p += 6;
    const records = u64(b, p); p += 8;
    p += 8; // base_id
    let cc = 0, sc = 0, min = 0, nulls = false;
    if (!sub) {
      cc = u32(b, p); p += 4;
      sc = u32(b, p); p += 4;
      if (cc === 703066) p += 8 + 8 + 8 + 1;
      p += 4; // first_run_value
      p += 6; // <1:SS
      p += 8; // distinct_states
      min = u32(b, p); p += 4;
      p += 4 + 4 + 8 + 8; // max, original min, sort order, row count
      nulls = b[p] !== 0; p += 1;
      p += 8 + 8; // rle runs
      p += 6; // SS:1>
    }
    const hasSub = b[p]; p += 1;
    let subRecords = 0;
    if (hasSub) subRecords = readCs(true).records;
    p += 6;
    return { records, cc, sc, min, nulls, subRecords };
  };
  for (let i = 0; i < nSeg; i++) {
    const s = readCs(false);
    out.push({ records: s.records, minDataId: s.min, hasNulls: s.nulls, bitPackedCount: s.subRecords, bitWidth: bitWidthOf(s.cc, s.sc) });
  }
  return out;
}

interface Segment { entries: Uint32Array; sub: Uint8Array }

/** The .idf file: per segment, a list of (value, repeat) runs and the bit-packed words they point into. */
function readIdf(b: Uint8Array): Segment[] {
  const out: Segment[] = [];
  let p = 0;
  while (p + 8 <= b.length) {
    const n = u64(b, p); p += 8;
    const entries = new Uint32Array(n * 2);
    for (let i = 0; i < n * 2; i++) entries[i] = u32(b, p + i * 4);
    p += n * 8;
    const subN = u64(b, p); p += 8;
    out.push({ entries, sub: b.subarray(p, p + subN * 8) });
    p += subN * 8;
  }
  return out;
}

/** The data ids of one segment's rows. */
function decodeSegment(seg: Segment, meta: SegMeta, base: number): Float64Array {
  const cap = meta.records;
  const n = seg.entries.length / 2;
  const reps: number[] = new Array(n);
  let total = 0;
  for (let i = 0; i < n; i++) {
    let rv = seg.entries[i * 2 + 1];
    if (cap && total >= cap) rv = 0;
    else if (cap && total + rv > cap) rv = cap - total;
    reps[i] = rv; total += rv;
  }
  const out = new Float64Array(total);
  const w = meta.bitWidth;
  let packed: Float64Array | null = null;
  if (meta.bitPackedCount > 0 && w > 0) {
    const words = seg.sub.length / 8;
    const dv = new DataView(seg.sub.buffer, seg.sub.byteOffset, seg.sub.byteLength);
    if (words === 1 && dv.getUint32(0, true) === 0 && dv.getUint32(4, true) === 0) packed = new Float64Array(meta.bitPackedCount).fill(base);
    else {
      const per = Math.floor(64 / w);
      packed = new Float64Array(words * per);
      let o = 0;
      for (let k = 0; k < words; k++) {
        const lo = dv.getUint32(k * 8, true), hi = dv.getUint32(k * 8 + 4, true);
        for (let j = 0; j < per; j++) {
          const s = j * w;
          let v: number;
          if (s + w <= 32) v = w === 32 ? lo : (lo >>> s) & ((1 << w) - 1) >>> 0;
          else if (s >= 32) v = w === 32 ? hi : (hi >>> (s - 32)) & ((1 << w) - 1);
          else v = ((lo >>> s) + (hi & (2 ** (s + w - 32) - 1)) * 2 ** (32 - s));
          packed[o++] = (v >>> 0) + base;
        }
      }
    }
  }
  let pos = 0, off = 0;
  for (let i = 0; i < n; i++) {
    const c = reps[i];
    if (!c) continue;
    const dv = seg.entries[i * 2];
    if (dv + off === 0xffffffff) {
      if (!packed) throw new Error('A column refers to packed values it does not have.');
      for (let k = 0; k < c; k++) out[pos++] = packed[off + k];
      off += c;
    } else { out.fill(dv, pos, pos + c); pos += c; }
  }
  return out;
}

// ── dictionaries ─────────────────────────────────────────────────────────────

/** Canonical Huffman decode of every string on one compressed dictionary page. */
function huffmanPage(buf: Uint8Array, encode: Uint8Array, offsets: number[], totalBits: number, general: boolean, charset: number): string[] {
  const len = new Uint8Array(256);
  for (let i = 0; i < 128; i++) { len[i * 2] = encode[i] & 15; len[i * 2 + 1] = encode[i] >> 4; }
  let max = 0;
  const count = new Uint32Array(17);
  for (let s = 0; s < 256; s++) if (len[s]) { count[len[s]]++; if (len[s] > max) max = len[s]; }
  if (!max) return offsets.map(() => '');
  const syms: number[] = [];
  for (let l = 1; l <= max; l++) for (let s = 0; s < 256; s++) if (len[s] === l) syms.push(s);
  const table = new Uint16Array(1 << max);
  let code = 0, idx = 0;
  for (let l = 1; l <= max; l++) {
    for (let k = 0; k < count[l]; k++) {
      const s = syms[idx++];
      const from = code << (max - l), to = (code + 1) << (max - l);
      for (let t = from; t < to && t < table.length; t++) table[t] = (s << 8) | l;
      code++;
    }
    code <<= 1;
  }
  // the bytes are stored in swapped pairs
  const bytes = new Uint8Array(buf.length + 4);
  for (let i = 0; i + 1 < buf.length; i += 2) { bytes[i] = buf[i + 1]; bytes[i + 1] = buf[i]; }
  if (buf.length % 2) bytes[buf.length - 1] = buf[buf.length - 1];
  const out: string[] = [];
  const mask = (1 << max) - 1;
  for (let i = 0; i < offsets.length; i++) {
    let pos = offsets[i];
    const end = i + 1 < offsets.length ? offsets[i + 1] : totalBits;
    const codes: number[] = [];
    while (pos < end) {
      const at = pos >> 3;
      const v = ((bytes[at] << 16) | (bytes[at + 1] << 8) | bytes[at + 2]) >> (24 - (pos & 7) - max) & mask;
      const e = table[v];
      const l = e & 255;
      if (!l) break;
      codes.push(e >> 8);
      pos += l;
    }
    if (general) {
      let s = '';
      for (let k = 0; k + 1 < codes.length; k += 2) s += String.fromCharCode(codes[k] | (codes[k + 1] << 8));
      out.push(s);
    } else {
      const hi = charset << 8;
      let s = '';
      for (const c of codes) s += String.fromCharCode(c | hi);
      out.push(s);
    }
  }
  return out;
}

/** A column's dictionary: data id (starting at 3) to value, in order. */
function readDictionary(b: Uint8Array): (string | number)[] {
  const type = s32(b, 0);
  let p = 4 + 24;
  if (type === 0 || type === 1) {
    const n = u64(b, p); p += 8;
    const size = u32(b, p); p += 4;
    const out: number[] = new Array(n);
    for (let i = 0; i < n; i++) {
      if (size === 4) out[i] = s32(b, p + i * 4);
      else if (type === 1) out[i] = f64(b, p + i * 8);
      else out[i] = s64(b, p + i * 8);
    }
    return out;
  }
  if (type !== 2) return [];
  p += 8 + 1 + 8; // string count, compressed flag, longest
  const pages = s64(b, p); p += 8;
  interface Page { compressed: boolean; text?: string; encode?: Uint8Array; buf?: Uint8Array; totalBits?: number; general?: boolean; charset?: number }
  const list: Page[] = [];
  for (let i = 0; i < pages; i++) {
    p += 8 + 1 + 8 + 8; // mask, nulls, start index, string count
    const compressed = b[p] === 1; p += 1;
    p += 4;
    if (!compressed) {
      p += 8;
      const used = u64(b, p); p += 8;
      const alloc = u64(b, p); p += 8;
      list.push({ compressed, text: new TextDecoder('utf-16le').decode(b.subarray(p, p + used * 2)) });
      p += alloc;
    } else {
      const totalBits = u32(b, p); p += 4;
      const kind = u32(b, p); p += 4;
      const bufLen = u64(b, p); p += 8;
      let charset = 0;
      if (kind === 703121) { charset = b[p]; p += 1; }
      p += 4;
      const encode = b.subarray(p, p + 128); p += 128;
      p += 8;
      list.push({ compressed, encode, buf: b.subarray(p, p + bufLen), totalBits, general: kind !== 703121, charset });
      p += bufLen;
    }
    p += 4;
  }
  const hn = u64(b, p); p += 8 + 4;
  const byPage = new Map<number, number[]>();
  for (let i = 0; i < hn; i++) {
    const off = u32(b, p + i * 8), pid = u32(b, p + i * 8 + 4);
    let a = byPage.get(pid);
    if (!a) byPage.set(pid, a = []);
    a.push(off);
  }
  const out: string[] = [];
  list.forEach((pg, id) => {
    if (!pg.compressed) { const parts = pg.text!.split('\0'); parts.pop(); for (const s of parts) out.push(s); return; }
    const offs = byPage.get(id);
    if (!offs) return;
    for (const s of huffmanPage(pg.buf!, pg.encode!, offs, pg.totalBits!, pg.general!, pg.charset!)) out.push(s);
  });
  return out;
}

// ── the model ────────────────────────────────────────────────────────────────

const TYPE_NAME: Record<number, string> = { 2: 'string', 6: 'int64', 8: 'double', 9: 'dateTime', 10: 'decimal', 11: 'boolean', 17: 'binary' };

type Row = Record<string, unknown>;
function rowsOf(db: SqliteFile, table: string): Row[] {
  try {
    const r = db.read(table);
    return r.rows.map(row => { const o: Row = {}; r.columns.forEach((c, i) => { o[c.name] = row[i]; }); return o; });
  } catch { return []; }
}
const id = (v: unknown) => (v === null || v === undefined ? NaN : Number(v));
const str = (v: unknown) => (typeof v === 'string' ? v : v === null || v === undefined ? undefined : String(v));

export interface PbixReadOptions { maxRows?: number; onProgress?: (done: number, total: number, table: string) => void }

/** Every table of the model with its rows, the measures and the relationships. */
export function readPbixModel(dataModel: Uint8Array, opts: PbixReadOptions = {}): PbixModel {
  const abf = openAbf(inflateDataModel(dataModel));
  const db = new SqliteFile(slice(abf, 'metadata.sqlitedb'));
  const notes: string[] = [];
  const maxRows = opts.maxRows ?? 5_000_000;

  const tables = rowsOf(db, 'Table');
  const cols = rowsOf(db, 'Column');
  const colStorage = new Map(rowsOf(db, 'ColumnStorage').map(r => [id(r.ID), r]));
  const dictStorage = new Map(rowsOf(db, 'DictionaryStorage').map(r => [id(r.ID), r]));
  const storageFile = new Map(rowsOf(db, 'StorageFile').map(r => [id(r.ID), str(r.FileName)]));
  const hierarchy = new Map(rowsOf(db, 'AttributeHierarchy').map(r => [id(r.ColumnID), id(r.AttributeHierarchyStorageID)]));
  const hierStorage = new Map(rowsOf(db, 'AttributeHierarchyStorage').map(r => [id(r.ID), id(r.StorageFileID)]));
  const partStorage = new Map(rowsOf(db, 'PartitionStorage').map(r => [id(r.ID), id(r.StoragePosition)]));
  const colParts = new Map<number, { file: string; pos: number }[]>();
  for (const r of rowsOf(db, 'ColumnPartitionStorage')) {
    const csId = id(r.ColumnStorageID);
    const f = storageFile.get(id(r.StorageFileID));
    if (!f) continue;
    const a = colParts.get(csId) ?? [];
    a.push({ file: f, pos: partStorage.get(id(r.PartitionStorageID)) ?? 0 });
    colParts.set(csId, a);
  }
  const measures = rowsOf(db, 'Measure');
  const partitions = rowsOf(db, 'Partition');
  const typeOf = (c: Row) => Number(c.Type ?? c.BindingType ?? 1);

  const out: PbixTable[] = [];
  const tableName = new Map<number, string>();
  const colName = new Map<number, string>();
  let done = 0;
  for (const t of tables) {
    const tid = id(t.ID), tname = str(t.Name) ?? `Table${tid}`;
    tableName.set(tid, tname);
    const own = cols.filter(c => id(c.TableID) === tid && [1, 2, 4].includes(typeOf(c)));
    const pt = partitions.filter(p => id(p.TableID) === tid);
    const calcTable = pt.length > 0 && pt.every(p => Number(p.Type) === 2);
    const columns: PbixColumn[] = [];
    const data: PbixValue[][] = [];
    let rowCount = 0, truncated = false;
    opts.onProgress?.(done++, tables.length, tname);
    for (const c of own) {
      const name = str(c.ExplicitName) ?? str(c.InferredName) ?? `Column${id(c.ID)}`;
      colName.set(id(c.ID), name);
      const dt = Number(c.ExplicitDataType) === 1 ? Number(c.InferredDataType ?? 2) : Number(c.ExplicitDataType ?? 2);
      const col: PbixColumn = {
        name, dataType: TYPE_NAME[dt] ?? 'string', kind: typeOf(c) === 2 ? 'calculated' : 'data',
        expression: typeOf(c) === 2 ? str(c.Expression) : undefined, formatString: str(c.FormatString), hidden: Number(c.IsHidden) === 1,
        summarizeBy: undefined, displayFolder: str(c.DisplayFolder), isKey: Number(c.IsKey) === 1,
      };
      let values: PbixValue[] = [];
      try { values = readColumn(abf, c, dt, colStorage, dictStorage, storageFile, hierarchy, hierStorage, colParts, maxRows); }
      catch (e) { notes.push(`${tname}[${name}] could not be read (${e instanceof Error ? e.message : 'unknown'})`); }
      columns.push(col);
      data.push(values);
      rowCount = Math.max(rowCount, values.length);
    }
    if (rowCount > maxRows) { truncated = true; rowCount = maxRows; }
    const rows: PbixValue[][] = new Array(rowCount);
    for (let r = 0; r < rowCount; r++) { const row: PbixValue[] = new Array(columns.length); for (let c = 0; c < columns.length; c++) row[c] = data[c][r] ?? null; rows[r] = row; }
    out.push({
      name: tname, hidden: Number(t.IsHidden) === 1, dataCategory: str(t.DataCategory), columns, rows, truncated, isCalculatedTable: calcTable,
      measures: measures.filter(m => id(m.TableID) === tid).map(m => ({ name: str(m.Name) ?? 'Measure', expression: str(m.Expression) ?? '', formatString: str(m.FormatString), displayFolder: str(m.DisplayFolder), description: str(m.Description) })),
    });
  }
  const rels: PbixRelationship[] = [];
  const card = (n: unknown) => (Number(n) === 1 ? 'one' : Number(n) === 2 ? 'many' : undefined);
  for (const r of rowsOf(db, 'Relationship')) {
    const fT = tableName.get(id(r.FromTableID)), tT = tableName.get(id(r.ToTableID));
    const fC = colName.get(id(r.FromColumnID)), tC = colName.get(id(r.ToColumnID));
    if (!fT || !tT || !fC || !tC) continue;
    rels.push({ fromTable: fT, fromColumn: fC, toTable: tT, toColumn: tC, isActive: Number(r.IsActive) !== 0, crossFilteringBehavior: Number(r.CrossFilteringBehavior) === 2 ? 'bothDirections' : undefined, fromCardinality: card(r.FromCardinality), toCardinality: card(r.ToCardinality) });
  }
  return { tables: out, relationships: rels, notes };
}

function readColumn(
  abf: Abf, c: Row, dt: number,
  colStorage: Map<number, Row>, dictStorage: Map<number, Row>, storageFile: Map<number, string | undefined>,
  hierarchy: Map<number, number>, hierStorage: Map<number, number>, colParts: Map<number, { file: string; pos: number }[]>, maxRows: number,
): PbixValue[] {
  const cs = colStorage.get(id(c.ColumnStorageID));
  if (!cs) return [];
  const ds = dictStorage.get(id(cs.DictionaryStorageID));
  const dictFile = ds ? storageFile.get(id(ds.StorageFileID)) : undefined;
  const hid = hierarchy.get(id(c.ID));
  const hidxFile = hid !== undefined ? storageFile.get(hierStorage.get(hid) ?? NaN) : undefined;
  const parts = (colParts.get(id(cs.ID)) ?? []).sort((a, b) => a.pos - b.pos);
  const dict = dictFile ? readDictionary(slice(abf, dictFile)) : null;
  if (!dict && !hidxFile) return [];
  const baseId = Number(ds?.BaseId ?? 0), magnitude = Number(ds?.Magnitude ?? 1) || 1;
  const out: PbixValue[] = [];
  const scale = dt === 10 ? 10000 : 1;
  for (const part of parts) {
    const segs = readIdf(slice(abf, part.file));
    const metas = readIdfMeta(slice(abf, part.file + 'meta'));
    for (let s = 0; s < metas.length && s < segs.length; s++) {
      const m = metas[s];
      const base = m.hasNulls ? NULL_ID : m.minDataId;
      const ids = decodeSegment(segs[s], m, base);
      if (dict) {
        for (let i = 0; i < ids.length && out.length < maxRows + 1; i++) {
          const k = ids[i] - FIRST_ID;
          const v = k >= 0 && k < dict.length ? dict[k] : null;
          out.push(typeof v === 'number' && scale !== 1 ? v / scale : v);
        }
      } else {
        for (let i = 0; i < ids.length && out.length < maxRows + 1; i++) {
          if (m.hasNulls && ids[i] === NULL_ID) { out.push(null); continue; }
          out.push((ids[i] + baseId) / magnitude / scale);
        }
      }
    }
  }
  return out;
}
