// Turns a DuckDB result (an Apache Arrow table) into MeeBI rows: big integers
// become numbers, decimals keep their scale, and dates and times become Excel
// date serials with a two-digit date format.

import type { Frame } from '../engine/pipeline';
import type { Raw } from '../engine/types';

// structural types, so this file does not pull Arrow into the main bundle
interface ArrowType { typeId: number; scale?: number; unit?: number; toString(): string }
interface ArrowField { name: string; type: ArrowType }
interface ArrowVector { get(i: number): unknown; isValid?(i: number): boolean }
export interface ArrowTable { numRows: number; schema: { fields: ArrowField[] }; getChildAt(i: number): ArrowVector | null }

const T_INT = 2, T_FLOAT = 3, T_DECIMAL = 7, T_DATE = 8, T_TIME = 9, T_TIMESTAMP = 10;
const DAY_MS = 86_400_000;
const UNIX_EPOCH_SERIAL = 25569;   // 1970-01-01 as an Excel serial

/** Milliseconds since 1970 → Excel serial (UTC, so dates never shift by a day). */
export const msToSerial = (ms: number) => ms / DAY_MS + UNIX_EPOCH_SERIAL;

/** A whole number too big for a double (above 2^53) keeps every digit as text: an ID such as
 *  9007199254740993 would otherwise become 9007199254740992 and match a different record. */
function bigToRaw(v: bigint, scale = 0): Raw {
  const n = Number(v);
  if (Number.isSafeInteger(n)) return scale ? n / Math.pow(10, scale) : n;
  if (!scale) return v.toString();
  const neg = v < 0n, digits = (neg ? -v : v).toString().padStart(scale + 1, '0');
  return `${neg ? '-' : ''}${digits.slice(0, -scale)}.${digits.slice(-scale)}`;
}

function toRaw(v: unknown, t: ArrowType): Raw {
  if (v === null || v === undefined) return null;
  switch (t.typeId) {
    case T_INT: case T_FLOAT: return typeof v === 'bigint' ? bigToRaw(v) : (v as number);
    case T_DECIMAL: return typeof v === 'bigint' ? bigToRaw(v, t.scale ?? 0) : Number(v) / Math.pow(10, t.scale ?? 0);
    case T_DATE: case T_TIMESTAMP: {
      const ms = v instanceof Date ? v.getTime() : Number(v);
      return isFinite(ms) ? msToSerial(ms) : null;
    }
    case T_TIME: {
      // unit: 0 s, 1 ms, 2 us, 3 ns
      const per = [1, 1e3, 1e6, 1e9][t.unit ?? 1];
      return Number(v) / per / 86_400;
    }
  }
  if (typeof v === 'bigint') return bigToRaw(v);
  if (typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean') return v;
  if (v instanceof Date) return msToSerial(v.getTime());
  if (typeof (v as { toJSON?: () => unknown }).toJSON === 'function') return JSON.stringify((v as { toJSON: () => unknown }).toJSON());
  return String(v);
}

function formatFor(t: ArrowType): string | undefined {
  if (t.typeId === T_DATE) return 'dd-mm-yyyy';
  if (t.typeId === T_TIMESTAMP) return 'dd-mm-yyyy hh:mm';
  if (t.typeId === T_TIME) return 'hh:mm:ss';
  return undefined;
}

export function arrowToFrame(table: ArrowTable, limit = Infinity): Frame {
  const fields = table.schema.fields;
  const n = Math.min(table.numRows, limit);
  const cols = fields.map((_, i) => table.getChildAt(i));
  const rows: Raw[][] = new Array(n);
  for (let r = 0; r < n; r++) {
    const row: Raw[] = new Array(fields.length);
    // a null date can come back as its raw day number, so the validity bits are checked first
    for (let c = 0; c < fields.length; c++) { const v = cols[c]; row[c] = v && v.isValid && !v.isValid(r) ? null : toRaw(v?.get(r), fields[c].type); }
    rows[r] = row;
  }
  return { headers: fields.map(f => f.name), rows, formats: fields.map(f => formatFor(f.type)) };
}
