# Desktop data bridge

Database connectors (PostgreSQL, MySQL / MariaDB, SQL Server, SQLite) need real
sockets and files, which a web page does not have. The web app calls three
optional objects on `window.meebiDesktop`; the desktop shell implements them.
When an object is missing, the matching connector shows "works in the MeeBI
desktop app" and nothing else changes.

The TypeScript types live in `src/io/databases.ts`. Queries are described in
`src/engine/queries.ts`. The desktop app implements all three in
`src-tauri/src/data/` (commands `db_*`, `http_fetch`, `folder_pick`, `folder_read`),
and `src/io/desktopData.ts` puts them on `window.meebiDesktop`.

How the desktop app does it:

- PostgreSQL, MySQL / MariaDB and SQLite use sqlx (pure Rust, SQLite compiled in);
  SQL Server uses tiberius with Windows' own TLS. Nothing needs installing.
- Each call opens a connection and closes it afterwards. PostgreSQL and MySQL
  sessions are set to read only and SQLite files are opened read only.
- SQL Server: leave User empty to sign in as the Windows user; `SERVER\INSTANCE`
  finds a named instance.
- Passwords that worked are kept in memory until MeeBI closes, and in Windows
  Credential Manager (service `MeeBI`, account = connection key) when Remember is
  ticked. Unticking Remember removes a stored one.
- Values: whole numbers outside JavaScript's safe range, and decimals with more
  than 15 significant digits, come back as text; dates as ISO text in local time;
  binary as `0x...` hex.

## `meebiDesktop.db` (DbBridge)

| Method | What it does |
| --- | --- |
| `kinds: DbKind[]` | Which of `postgres`, `mysql`, `sqlserver`, `sqlite` the shell supports. |
| `test(conn, password?, remember?)` | Open and close a connection. Returns `{ version? }`. If `remember` is true, store the password in the OS credential store (Windows Credential Manager, macOS Keychain, libsecret) under the connection key. Throw an `Error` with a plain message on failure. |
| `listTables(conn, password?)` | Tables and views: `{ schema?, name, kind: 'table' \| 'view', rows? }[]`. |
| `query(conn, sql, limit, password?)` | Run one SELECT and return at most `limit` rows: `{ columns: { name, type }[], rows: unknown[][], truncated? }`. `type` is the database's own type name (`int8`, `numeric(10,2)`, `datetime2`, …); MeeBI uses it to type numbers and dates. Dates may come back as ISO strings or `Date`; big integers as strings or `bigint`. |
| `pickFile?()` | SQLite only: native open dialog, returns a path or `null`. |
| `cancel?()` | Cancel the running query. |

`conn` is `{ kind, host?, port?, database?, user?, file?, ssl? }`. The password is
only passed when the user just typed it; otherwise the shell looks it up by
connection key (`kind://user@host:port/database`, or `sqlite:<file>`). Passwords
are never written into the workbook.

MeeBI sends SQL in the database's own dialect, including steps it pushes down
from the query editor (WHERE, GROUP BY, ORDER BY, LIMIT or TOP), so the shell
runs the text as given.

## `meebiDesktop.http` (HttpBridge, optional)

`fetch(url, { method, headers, body? })` returning `{ status, statusText, headers, text }`.
Used by the REST and GraphQL connectors so APIs that block browser requests
(no CORS headers) still work in the desktop app.

## `meebiDesktop.folder` (FolderBridge, optional)

`pick()` returns `{ path, files: { name, data: Uint8Array }[] }` or `null`;
`read(path)` returns the files again (CSV, text, Excel, JSON and Parquet files in
the folder and its subfolders). The native command sends them as one binary
message: u32 count, then per file u32 name length, name, u32 data length, data. With it, a folder query refreshes without
asking the user to pick the folder again.
