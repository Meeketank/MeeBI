// Live SQL databases (PostgreSQL, MySQL / MariaDB, SQL Server, SQLite).
//
// Database drivers need real network sockets and files, which a web page does
// not have, so the desktop app does the talking: it exposes `window.meebiDesktop.db`
// (the DbBridge below) and MeeBI calls it. In the web version the connectors
// are shown as desktop-only. Passwords are handed to the desktop app, which
// keeps them in the operating system's credential store; they are never saved
// in the workbook file.

import type { DbConnection, DbKind } from '../engine/queries';
import type { Frame, SqlDialect } from '../engine/pipeline';
import type { Raw } from '../engine/types';
import { msToSerial } from './arrowFrame';

export interface DbTableInfo { schema?: string; name: string; kind: 'table' | 'view'; rows?: number }
export interface DbColumnInfo { name: string; type: string }
export interface DbQueryResult { columns: DbColumnInfo[]; rows: unknown[][]; truncated?: boolean }

/** What the desktop shell implements. `password` is only sent when the user just typed it. */
export interface DbBridge {
  kinds: DbKind[];
  test(conn: DbConnection, password?: string, remember?: boolean): Promise<{ version?: string }>;
  listTables(conn: DbConnection, password?: string): Promise<DbTableInfo[]>;
  query(conn: DbConnection, sql: string, limit: number, password?: string): Promise<DbQueryResult>;
  /** SQLite: let the user pick a database file; returns its path */
  pickFile?(): Promise<string | null>;
  cancel?(): Promise<void>;
}

/** Desktop-only plain HTTP (no browser CORS rules), used by the REST connector when present. */
export interface HttpBridge {
  fetch(url: string, init: { method: string; headers: Record<string, string>; body?: string }): Promise<{ status: number; statusText: string; headers: Record<string, string>; text: string }>;
}

/** Desktop-only folder access, so a folder query refreshes without asking again. */
export interface FolderBridge {
  pick(): Promise<{ path: string; files: { name: string; data: Uint8Array }[] } | null>;
  read(path: string): Promise<{ name: string; data: Uint8Array }[]>;
}

interface ShellExtras { db?: DbBridge; http?: HttpBridge; folder?: FolderBridge }
const shell = (): ShellExtras | undefined => (globalThis as { meebiDesktop?: ShellExtras }).meebiDesktop;

export const dbBridge = (): DbBridge | null => shell()?.db ?? null;
export const httpBridge = (): HttpBridge | null => shell()?.http ?? null;
export const folderBridge = (): FolderBridge | null => shell()?.folder ?? null;

export const dialectOf = (k: DbKind): SqlDialect => k;

export function connectionKey(c: DbConnection): string {
  return c.kind === 'sqlite' ? `sqlite:${c.file ?? ''}` : `${c.kind}://${c.user ?? ''}@${c.host ?? ''}:${c.port ?? ''}/${c.database ?? ''}`;
}

/** SELECT for a picked table, quoted for the database. */
export function tableSql(kind: DbKind, t: DbTableInfo): string {
  const q = (s: string) => (kind === 'mysql' ? '`' + s.replace(/`/g, '``') + '`' : kind === 'sqlserver' ? '[' + s.replace(/]/g, ']]') + ']' : '"' + s.replace(/"/g, '""') + '"');
  return `SELECT * FROM ${t.schema ? `${q(t.schema)}.` : ''}${q(t.name)}`;
}

const DATE_TYPE = /\b(date|datetime|datetime2|smalldatetime|timestamp|timestamptz|datetimeoffset)\b/i;
const NUM_TYPE = /\b(int|integer|bigint|smallint|tinyint|decimal|numeric|real|float|double|money|smallmoney|number)\b/i;
const ISO = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?(Z|[+-]\d{2}:?\d{2})?$/;

function dateCell(v: unknown): Raw {
  if (v instanceof Date) return msToSerial(v.getTime() - v.getTimezoneOffset() * 60_000);
  if (typeof v === 'number') return v;
  const m = typeof v === 'string' ? ISO.exec(v.trim()) : null;
  if (!m) return v === null || v === undefined ? null : String(v);
  const ms = Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] ?? 0), +(m[5] ?? 0), Math.floor(+(m[6] ?? 0)));
  return msToSerial(ms);
}

/** Rows from the desktop shell → a Frame with numbers and dates typed by the column types. */
export function dbResultToFrame(res: DbQueryResult): Frame {
  const kinds = res.columns.map(c => (DATE_TYPE.test(c.type) ? 'date' : NUM_TYPE.test(c.type) ? 'num' : 'other'));
  const rows: Raw[][] = res.rows.map(r => r.map((v, i): Raw => {
    if (v === null || v === undefined) return null;
    if (kinds[i] === 'date') return dateCell(v);
    // an ID above 2^53 keeps every digit as text rather than turning into a neighbouring number
    if (typeof v === 'bigint') return Number.isSafeInteger(Number(v)) ? Number(v) : v.toString();
    if (kinds[i] === 'num' && typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v))) return Number(v);
    if (typeof v === 'number' || typeof v === 'string' || typeof v === 'boolean') return v;
    if (v instanceof Date) return dateCell(v);
    return JSON.stringify(v);
  }));
  return {
    headers: res.columns.map(c => c.name),
    rows,
    formats: res.columns.map((c, i) => (kinds[i] === 'date' ? (/time|offset/i.test(c.type) && !/^date$/i.test(c.type) ? 'dd-mm-yyyy hh:mm' : 'dd-mm-yyyy') : undefined)),
    ...(res.truncated ? { partial: `Only the first ${rows.length.toLocaleString()} rows were read (the most a sheet holds); the table has more. Open it as Big Data, or add a filter in SQL, to work with every row.` } : {}),
  };
}
