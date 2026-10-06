// Data connectors for the page: the `db`, `http` and `folder` helpers on window.meebiDesktop
// (docs/desktop-data-bridge.md). The page calls these commands through src/io/desktopData.ts.
//
// - db_*: PostgreSQL, MySQL / MariaDB, SQLite (sqlx_db.rs) and SQL Server (mssql.rs, Windows)
// - http_fetch: plain HTTP without browser CORS rules (http.rs)
// - folder_*: pick a folder once, read it again on every refresh (folder.rs)
//
// Nothing here runs unless the user asks: no background connections, no polling.

mod folder;
mod http;
#[cfg(windows)]
mod mssql;
mod secrets;
mod sql;
mod sqlx_db;
mod values;

use std::collections::HashMap;
use std::sync::Mutex;

use serde::Serialize;
use tauri::ipc::Response;
use tauri_plugin_dialog::DialogExt;
use tokio_util::sync::CancellationToken;

use sql::{DbConn, DbKind};
use values::Cell;

/// The most rows one query brings back (one more than Excel's sheet holds, so the page can tell).
const MAX_ROWS: usize = 1_048_576;

#[derive(Serialize)]
pub struct ColumnInfo {
    pub name: String,
    #[serde(rename = "type")]
    pub ty: String,
}

#[derive(Serialize)]
pub struct QueryResult {
    pub columns: Vec<ColumnInfo>,
    pub rows: Vec<Vec<Cell>>,
    pub truncated: bool,
}

#[derive(Serialize)]
pub struct TableInfo {
    #[serde(skip_serializing_if = "Option::is_none")]
    schema: Option<String>,
    name: String,
    kind: &'static str,
    #[serde(skip_serializing_if = "Option::is_none")]
    rows: Option<f64>,
}

#[derive(Serialize)]
pub struct TestResult {
    version: Option<String>,
}

/// TLS for HTTP and the database drivers: rustls with ring (pure Rust, no system libraries).
pub fn install_tls() {
    if rustls::crypto::CryptoProvider::get_default().is_none() {
        let _ = rustls::crypto::ring::default_provider().install_default();
    }
}

enum Conn {
    Sqlx(sqlx_db::Conn),
    #[cfg(windows)]
    Ms(mssql::Conn),
}

impl Conn {
    async fn open(c: &DbConn, password: Option<&str>) -> Result<Conn, String> {
        install_tls();
        match c.kind {
            #[cfg(windows)]
            DbKind::Sqlserver => mssql::connect(c, password).await.map(Conn::Ms),
            #[cfg(not(windows))]
            DbKind::Sqlserver => Err("SQL Server connections work in MeeBI for Windows.".into()),
            _ => sqlx_db::connect(c, password).await.map(Conn::Sqlx),
        }
    }

    async fn query(&mut self, sql: &str, limit: usize) -> Result<QueryResult, String> {
        match self {
            Conn::Sqlx(c) => c.query(sql, limit).await,
            #[cfg(windows)]
            Conn::Ms(c) => c.query(sql, limit).await,
        }
    }

    async fn close(self) {
        match self {
            Conn::Sqlx(c) => c.close().await,
            #[cfg(windows)]
            Conn::Ms(c) => c.close().await,
        }
    }
}

/// Clearer words for the errors people meet most when connecting.
fn explain(c: &DbConn, had_password: bool, e: String) -> String {
    let l = e.to_lowercase();
    if !had_password && c.kind != DbKind::Sqlite && (l.contains("password") || l.contains("login failed") || l.contains("access denied")) {
        return format!("{e}. Type the password again; it wasn't remembered on this computer.");
    }
    e
}

/// Open a connection, run `f` on it, and always close it again.
async fn with_conn<T>(c: &DbConn, password: Option<String>, f: impl AsyncFnOnce(&mut Conn) -> Result<T, String>) -> Result<T, String> {
    let had = password.is_some();
    let mut conn = Conn::open(c, password.as_deref()).await.map_err(|e| explain(c, had, e))?;
    let r = f(&mut conn).await;
    conn.close().await;
    r
}

fn first_text(r: &QueryResult) -> Option<String> {
    match r.rows.first()?.first()? {
        Cell::Text(s) => Some(s.clone()),
        Cell::Null => None,
        other => Some(serde_json::to_string(other).unwrap_or_default()),
    }
}

// ── Cancel ─────────────────────────────────────────────────────────────────

/// Queries running now share one token; Cancel fires it and the next query gets a fresh one.
static CANCEL: Mutex<Option<CancellationToken>> = Mutex::new(None);

fn cancel_token() -> CancellationToken {
    CANCEL.lock().unwrap().get_or_insert_with(CancellationToken::new).clone()
}

/// Run `f` until it finishes or the user clicks Stop (dropping it closes the connection).
async fn cancellable<T>(f: impl std::future::Future<Output = Result<T, String>>) -> Result<T, String> {
    let token = cancel_token();
    tokio::select! {
        r = f => r,
        _ = token.cancelled() => Err("Stopped.".into()),
    }
}

fn cancel_all() {
    if let Some(t) = CANCEL.lock().unwrap().take() {
        t.cancel();
    }
}

// ── Commands ───────────────────────────────────────────────────────────────

#[tauri::command]
pub fn db_kinds() -> Vec<&'static str> {
    if cfg!(windows) { vec!["postgres", "mysql", "sqlserver", "sqlite"] } else { vec!["postgres", "mysql", "sqlite"] }
}

#[tauri::command]
pub async fn db_test(conn: DbConn, password: Option<String>, remember: Option<bool>) -> Result<TestResult, String> {
    let key = conn.key();
    let typed = password.filter(|p| !p.is_empty());
    let pw = typed.clone().or_else(|| secrets::lookup(&key));
    let kind = conn.kind;
    let raw = cancellable(with_conn(&conn, pw, async |c| c.query(sql::version_sql(kind), 1).await)).await?;
    // only a password that worked is kept
    if let Some(p) = typed {
        secrets::keep(&key, &p, remember.unwrap_or(false))?;
    }
    Ok(TestResult { version: first_text(&raw).map(|v| sql::short_version(kind, &v)) })
}

#[tauri::command]
pub async fn db_list_tables(conn: DbConn, password: Option<String>) -> Result<Vec<TableInfo>, String> {
    let pw = secrets::resolve(&conn.key(), password, None)?;
    let kind = conn.kind;
    let text = sql::list_tables_sql(kind, conn.database());
    let small_file = kind == DbKind::Sqlite && conn.file.as_deref().and_then(|f| std::fs::metadata(f).ok()).is_some_and(|m| m.len() < 200_000_000);
    let omit_schema = kind == DbKind::Mysql && conn.database().is_some();
    cancellable(with_conn(&conn, pw, async |c| {
        let r = c.query(&text, 100_000).await?;
        let mut out = Vec::new();
        for row in r.rows {
            let txt = |v: &Cell| match v { Cell::Text(s) => Some(s.clone()), _ => None };
            let Some(name) = row.get(1).and_then(txt) else { continue };
            let rows = match row.get(3) {
                Some(Cell::Int(n)) => Some(*n as f64),
                Some(Cell::Num(n)) => Some(*n),
                _ => None,
            };
            let kind_s = if row.get(2).and_then(txt).as_deref() == Some("view") { "view" } else { "table" };
            out.push(TableInfo { schema: if omit_schema { None } else { row.first().and_then(txt) }, name, kind: kind_s, rows });
        }
        // SQLite keeps no row estimates; counting is quick for files of ordinary size
        if small_file {
            for t in out.iter_mut().filter(|t| t.kind == "table") {
                let q = format!("SELECT COUNT(*) FROM {}", sql::quote_ident(kind, &t.name));
                if let Ok(r) = c.query(&q, 1).await {
                    if let Some(Cell::Int(n)) = r.rows.first().and_then(|r| r.first()) {
                        t.rows = Some(*n as f64);
                    }
                }
            }
        }
        Ok(out)
    }))
    .await
}

#[tauri::command]
pub async fn db_query(conn: DbConn, sql: String, limit: f64, password: Option<String>) -> Result<QueryResult, String> {
    let pw = secrets::resolve(&conn.key(), password, None)?;
    let text = sql::clean_sql(&sql)?;
    let limit = if limit.is_finite() && limit > 0.0 { (limit as usize).min(MAX_ROWS) } else { 0 };
    cancellable(with_conn(&conn, pw, async |c| c.query(&text, limit).await)).await
}

#[tauri::command]
pub fn db_cancel() {
    cancel_all();
}

#[tauri::command]
pub async fn db_pick_file(app: tauri::AppHandle) -> Option<String> {
    let path = app
        .dialog()
        .file()
        .set_title("Open a SQLite database")
        .add_filter("SQLite database", &["db", "sqlite", "sqlite3", "db3", "s3db", "sl3"])
        .add_filter("All files", &["*"])
        .blocking_pick_file()?
        .into_path()
        .ok()?;
    Some(path.to_string_lossy().to_string())
}

#[tauri::command]
pub async fn http_fetch(url: String, method: String, headers: HashMap<String, String>, body: Option<String>) -> Result<http::HttpResponse, String> {
    http::fetch(&url, &method, headers, body).await
}

#[tauri::command]
pub async fn folder_pick(app: tauri::AppHandle) -> Option<String> {
    let path = app.dialog().file().set_title("Pick a folder").blocking_pick_folder()?.into_path().ok()?;
    Some(path.to_string_lossy().to_string())
}

#[tauri::command]
pub async fn folder_read(path: String) -> Result<Response, String> {
    let p = std::path::PathBuf::from(path);
    tauri::async_runtime::spawn_blocking(move || folder::read(&p)).await.map_err(|e| e.to_string())?.map(Response::new)
}
