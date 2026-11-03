// Saved queries ("Get data"): where the data comes from and the applied steps.
// Saved with the workbook. Secrets (passwords, API keys) are never written to
// the file unless the user ticks "Save in this workbook".

import type { QueryStep } from './pipeline';
import type { IncrementalRefresh } from './incremental';

export type DbKind = 'postgres' | 'mysql' | 'sqlserver' | 'sqlite';

export interface DbConnection {
  kind: DbKind;
  host?: string;
  port?: number;
  database?: string;
  user?: string;
  /** SQLite: path of the database file on this computer */
  file?: string;
  ssl?: boolean;
}

export interface HttpHeader { name: string; value: string; /** kept for this session only, not saved in the file */ secret?: boolean }

export type Paging =
  | { kind: 'none' }
  | { kind: 'page'; param: string; start: number; sizeParam?: string; size?: number; maxPages: number }
  | { kind: 'offset'; param: string; sizeParam: string; size: number; maxPages: number }
  | { kind: 'cursor'; param: string; cursorPath: string; maxPages: number }
  | { kind: 'link'; nextPath?: string; maxPages: number };

export type QuerySource =
  | { kind: 'table'; table: string }
  | { kind: 'rest'; url: string; method: 'GET' | 'POST'; headers: HttpHeader[]; body?: string; recordsPath?: string; paging: Paging }
  | { kind: 'graphql'; url: string; query: string; variables?: string; headers: HttpHeader[]; recordsPath?: string }
  | { kind: 'folder'; folder: string; files: string[]; include?: string; path?: string }
  | { kind: 'bigfile'; view: string; fileName: string; sql?: string; columns: string[] }
  | { kind: 'database'; conn: DbConnection; sql: string; table?: string; columns: string[] }
  /** a JSON, XML, Parquet, SQLite or Excel file picked on this computer (picked again to refresh in a browser) */
  | { kind: 'file'; fileName: string; /** the name the picked file is kept under when another file has the same name (sales.csv#2) */ fileKey?: string; format: DataFormat; recordsPath?: string; table?: string; expand?: boolean }
  /** a file at a web address: CSV, JSON, XML, Parquet, SQLite, Excel online or Google Sheets */
  | { kind: 'link'; url: string; format: DataFormat | 'auto'; recordsPath?: string; table?: string; expand?: boolean }
  | { kind: 'odata'; url: string; headers: HttpHeader[]; maxPages: number; expand?: boolean }
  /** Power Query M typed or pasted into the Advanced Editor, run by MeeBI's M interpreter */
  | { kind: 'm'; code: string };

export type DataFormat = 'csv' | 'json' | 'xml' | 'parquet' | 'excel' | 'sqlite' | 'pdf';

export interface SavedQuery {
  id: string;
  name: string;
  source: QuerySource;
  steps: QueryStep[];
  /** the workbook table the result is loaded into */
  tableId?: string;
  loadedAt?: number;
  rows?: number;
  /** refresh only brings in rows past the highest value of this column, and adds them to the table */
  incremental?: IncrementalRefresh;
}

export const SOURCE_LABEL: Record<QuerySource['kind'], string> = {
  table: 'Workbook table', rest: 'REST API', graphql: 'GraphQL API', folder: 'Folder', bigfile: 'Big file (DuckDB)', database: 'Database',
  file: 'File', link: 'Web file', odata: 'OData feed', m: 'M code',
};

export const DB_LABEL: Record<DbKind, string> = { postgres: 'PostgreSQL', mysql: 'MySQL / MariaDB', sqlserver: 'SQL Server', sqlite: 'SQLite' };
export const DB_PORT: Record<DbKind, number | undefined> = { postgres: 5432, mysql: 3306, sqlserver: 1433, sqlite: undefined };

export function describeSource(s: QuerySource): string {
  switch (s.kind) {
    case 'table': return `Table ${s.table}`;
    case 'rest': return `${s.method} ${s.url}`;
    case 'graphql': return `GraphQL ${s.url}`;
    case 'folder': return `Folder ${s.folder} (${s.files.length} file${s.files.length === 1 ? '' : 's'})`;
    case 'bigfile': return `${s.fileName}${s.sql ? ' (SQL)' : ''}`;
    case 'file': return `${s.fileName}${s.table ? `, ${s.table}` : ''}`;
    case 'link': return `${s.url}${s.table ? `, ${s.table}` : ''}`;
    case 'odata': return s.url;
    case 'm': { const n = (s.code.match(/^\s*(?:#"(?:[^"]|"")*"|[A-Za-z_][\w.]*)\s*=(?!>)/gm) ?? []).length; return n > 1 ? `${n} steps of M` : 'M expression'; }
    case 'database': return `${DB_LABEL[s.conn.kind]} ${s.conn.kind === 'sqlite' ? s.conn.file ?? '' : `${s.conn.host ?? ''}/${s.conn.database ?? ''}`}${s.table ? `, ${s.table}` : ''}`;
  }
}
