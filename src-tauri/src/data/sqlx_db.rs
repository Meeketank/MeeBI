// PostgreSQL, MySQL / MariaDB and SQLite through sqlx (pure Rust; SQLite is compiled in).
// Every call opens its own connection and closes it when done, so nothing stays connected
// in the background. Sessions are read only: a query can't change the database.

use std::time::Duration;

use futures_util::TryStreamExt;
use sqlx::mysql::{MySqlConnectOptions, MySqlConnection, MySqlRow, MySqlSslMode};
use sqlx::postgres::{PgConnectOptions, PgConnection, PgRow, PgSslMode};
use sqlx::sqlite::{SqliteConnectOptions, SqliteConnection, SqliteRow};
use sqlx::{AssertSqlSafe, Column, ConnectOptions, Connection, Executor, Row, SqlSafeStr, Statement, TypeInfo, ValueRef};

use super::sql::{DbConn, DbKind};
use super::values::{printable, Cell};
use super::{ColumnInfo, QueryResult};

const CONNECT_TIMEOUT: Duration = Duration::from_secs(20);

pub enum Conn {
    Pg(PgConnection),
    My(MySqlConnection),
    Lite(SqliteConnection),
}

fn err(e: sqlx::Error) -> String {
    match e {
        sqlx::Error::Database(d) => d.message().to_string(),
        sqlx::Error::Io(io) => format!("Couldn't reach the server: {io}"),
        sqlx::Error::Tls(t) => format!("The encrypted connection failed: {t}"),
        other => other.to_string(),
    }
}

async fn timed<T>(f: impl std::future::Future<Output = Result<T, sqlx::Error>>) -> Result<T, String> {
    match tokio::time::timeout(CONNECT_TIMEOUT, f).await {
        Ok(r) => r.map_err(err),
        Err(_) => Err("The server didn't answer within 20 seconds. Check the server name and port, and that the database allows connections from this computer.".into()),
    }
}

pub async fn connect(c: &DbConn, password: Option<&str>) -> Result<Conn, String> {
    let port = c.port()?;
    match c.kind {
        DbKind::Postgres => {
            let mut o = PgConnectOptions::new_without_pgpass()
                .host(&c.host())
                .port(port.unwrap_or(5432))
                .ssl_mode(if c.ssl() { PgSslMode::Require } else { PgSslMode::Prefer })
                .application_name("MeeBI")
                .statement_cache_capacity(0)
                .disable_statement_logging();
            if let Some(u) = c.user() { o = o.username(u); }
            if let Some(p) = password { o = o.password(p); }
            if let Some(d) = c.database() { o = o.database(d); }
            let mut conn = timed(o.connect()).await?;
            conn.execute("SET SESSION CHARACTERISTICS AS TRANSACTION READ ONLY").await.map_err(err)?;
            Ok(Conn::Pg(conn))
        }
        DbKind::Mysql => {
            let mut o = MySqlConnectOptions::new()
                .host(&c.host())
                .port(port.unwrap_or(3306))
                .ssl_mode(if c.ssl() { MySqlSslMode::Required } else { MySqlSslMode::Preferred })
                .statement_cache_capacity(0)
                .disable_statement_logging();
            if let Some(u) = c.user() { o = o.username(u); }
            if let Some(p) = password { o = o.password(p); }
            if let Some(d) = c.database() { o = o.database(d); }
            let mut conn = timed(o.connect()).await?;
            // older servers don't know READ ONLY; reading still works there
            let _ = conn.execute("SET SESSION TRANSACTION READ ONLY").await;
            Ok(Conn::My(conn))
        }
        DbKind::Sqlite => {
            let file = c.file.as_deref().map(str::trim).filter(|f| !f.is_empty()).ok_or("Pick the database file first.")?;
            if !std::path::Path::new(file).is_file() {
                return Err(format!("{file} was not found."));
            }
            let o = SqliteConnectOptions::new().filename(file).read_only(true).create_if_missing(false).disable_statement_logging();
            Ok(Conn::Lite(timed(o.connect()).await?))
        }
        DbKind::Sqlserver => Err("SQL Server goes through its own driver.".into()),
    }
}

impl Conn {
    pub async fn close(self) {
        let _ = match self {
            Conn::Pg(c) => c.close().await,
            Conn::My(c) => c.close().await,
            Conn::Lite(c) => c.close().await,
        };
    }

    /// Run one statement and return its columns and at most `limit` rows.
    pub async fn query(&mut self, sql: &str, limit: usize) -> Result<QueryResult, String> {
        macro_rules! run {
            ($conn:expr, $cell:path) => {{
                // the statement's columns first, so even an empty result has headings
                let mut columns: Vec<ColumnInfo> = match $conn.prepare(AssertSqlSafe(sql.to_string()).into_sql_str()).await {
                    Ok(st) => st.columns().iter().map(|c| ColumnInfo { name: c.name().to_string(), ty: c.type_info().name().to_string() }).collect(),
                    Err(_) => Vec::new(),
                };
                let mut rows: Vec<Vec<Cell>> = Vec::new();
                let mut truncated = false;
                if limit > 0 || columns.is_empty() {
                    let mut stream = sqlx::query(AssertSqlSafe(sql.to_string())).fetch(&mut *$conn);
                    while let Some(row) = stream.try_next().await.map_err(err)? {
                        if columns.is_empty() {
                            columns = row.columns().iter().map(|c| ColumnInfo { name: c.name().to_string(), ty: c.type_info().name().to_string() }).collect();
                        }
                        if rows.len() >= limit {
                            truncated = true;
                            break;
                        }
                        rows.push((0..row.len()).map(|i| $cell(&row, i)).collect());
                    }
                }
                Ok(QueryResult { columns, rows, truncated })
            }};
        }
        match self {
            Conn::Pg(c) => run!(c, pg_cell),
            Conn::My(c) => run!(c, my_cell),
            Conn::Lite(c) => run!(c, lite_cell),
        }
    }
}

macro_rules! get {
    ($row:expr, $i:expr, $t:ty) => {
        $row.try_get::<$t, _>($i).ok()
    };
}

fn fallback_text<R: Row>(row: &R, i: usize, ty: &str) -> Cell
where
    String: for<'r> sqlx::Decode<'r, R::Database>,
    usize: sqlx::ColumnIndex<R>,
{
    row.try_get_unchecked::<String, _>(i).ok().and_then(printable).map(Cell::Text).unwrap_or_else(|| Cell::text(format!("({})", ty.to_lowercase())))
}

fn pg_cell(row: &PgRow, i: usize) -> Cell {
    use sqlx::postgres::types::{Oid, PgInterval, PgMoney};
    let Ok(raw) = row.try_get_raw(i) else { return Cell::Null };
    if raw.is_null() {
        return Cell::Null;
    }
    let ty = raw.type_info().name().to_ascii_uppercase();
    let v = match ty.as_str() {
        "BOOL" => get!(row, i, bool).map(Cell::Bool),
        "INT2" => get!(row, i, i16).map(|v| Cell::Int(v.into())),
        "INT4" => get!(row, i, i32).map(|v| Cell::Int(v.into())),
        "INT8" => get!(row, i, i64).map(Cell::int),
        "OID" => get!(row, i, Oid).map(|v| Cell::Int(v.0.into())),
        "FLOAT4" => get!(row, i, f32).map(|v| Cell::float(v.into())),
        "FLOAT8" => get!(row, i, f64).map(Cell::float),
        // read from the wire format, so numbers past the 28 digits a Decimal holds keep every digit
        "NUMERIC" => pg_numeric_text(&raw).or_else(|| get!(row, i, rust_decimal::Decimal).map(|d| d.to_string())).map(|t| Cell::decimal(&t)),
        "MONEY" => get!(row, i, PgMoney).map(|m| Cell::decimal(&m.to_decimal(2).to_string())),
        "DATE" => get!(row, i, chrono::NaiveDate).map(Cell::date),
        "TIME" => get!(row, i, chrono::NaiveTime).map(Cell::time),
        "TIMESTAMP" => get!(row, i, chrono::NaiveDateTime).map(Cell::datetime),
        "TIMESTAMPTZ" => get!(row, i, chrono::DateTime<chrono::Utc>).map(Cell::instant),
        "UUID" => get!(row, i, uuid::Uuid).map(|u| Cell::text(u.to_string())),
        "JSON" | "JSONB" => get!(row, i, serde_json::Value).map(|j| Cell::text(j.to_string())),
        "BYTEA" => get!(row, i, Vec<u8>).map(|b| Cell::bytes(&b)),
        "INTERVAL" => get!(row, i, PgInterval).map(|v| Cell::text(interval_text(v.months, v.days, v.microseconds))),
        t if t.ends_with("[]") => get!(row, i, Vec<Option<String>>)
            .map(|a| serde_json::to_string(&a).unwrap_or_default())
            .or_else(|| get!(row, i, Vec<Option<i64>>).map(|a| serde_json::to_string(&a).unwrap_or_default()))
            .or_else(|| get!(row, i, Vec<Option<i32>>).map(|a| serde_json::to_string(&a).unwrap_or_default()))
            .or_else(|| get!(row, i, Vec<Option<f64>>).map(|a| serde_json::to_string(&a).unwrap_or_default()))
            .map(Cell::Text),
        _ => get!(row, i, String).map(Cell::Text),
    };
    v.unwrap_or_else(|| fallback_text(row, i, &ty))
}

/// A PostgreSQL NUMERIC written out in full from its binary form (base-10000 digits, a weight, a
/// sign and the digits after the point), or None when it didn't arrive as binary. NaN and infinities
/// come out as words; the page shows them as text.
fn pg_numeric_text(raw: &sqlx::postgres::PgValueRef<'_>) -> Option<String> {
    if raw.format() != sqlx::postgres::PgValueFormat::Binary {
        return None;
    }
    numeric_from_binary(raw.as_bytes().ok()?)
}

fn numeric_from_binary(b: &[u8]) -> Option<String> {
    let word = |k: usize| -> Option<u16> { Some(u16::from_be_bytes([*b.get(k)?, *b.get(k + 1)?])) };
    let ndigits = word(0)? as usize;
    let weight = word(2)? as i16 as i64;
    let sign = word(4)?;
    let dscale = word(6)? as usize;
    match sign {
        0xC000 => return Some("NaN".into()),
        0xD000 => return Some("Infinity".into()),
        0xF000 => return Some("-Infinity".into()),
        0x0000 | 0x4000 => {}
        _ => return None,
    }
    let digits: Vec<u16> = (0..ndigits).map(|k| word(8 + 2 * k)).collect::<Option<_>>()?;
    let group = |k: i64| -> u16 { if k >= 0 && (k as usize) < digits.len() { digits[k as usize] } else { 0 } };
    let mut int = String::new();
    for k in 0..=weight.max(-1) {
        let g = group(k);
        if int.is_empty() { if g != 0 { int = g.to_string(); } } else { int.push_str(&format!("{g:04}")); }
    }
    if int.is_empty() { int.push('0'); }
    let mut frac = String::new();
    let mut k = weight + 1;
    while frac.len() < dscale {
        frac.push_str(&format!("{:04}", group(k)));
        k += 1;
    }
    frac.truncate(dscale);
    let neg = sign == 0x4000 && (int != "0" || frac.chars().any(|c| c != '0'));
    Some(format!("{}{}{}{}", if neg { "-" } else { "" }, int, if frac.is_empty() { "" } else { "." }, frac))
}

fn interval_text(months: i32, days: i32, micros: i64) -> String {
    let mut parts = Vec::new();
    if months != 0 { parts.push(format!("{months} mon{}", if months.abs() == 1 { "" } else { "s" })); }
    if days != 0 { parts.push(format!("{days} day{}", if days.abs() == 1 { "" } else { "s" })); }
    if micros != 0 || parts.is_empty() {
        let s = micros.abs() / 1_000_000;
        parts.push(format!("{}{:02}:{:02}:{:02}", if micros < 0 { "-" } else { "" }, s / 3600, s / 60 % 60, s % 60));
    }
    parts.join(" ")
}

fn my_cell(row: &MySqlRow, i: usize) -> Cell {
    use sqlx::mysql::types::MySqlTime;
    let Ok(raw) = row.try_get_raw(i) else { return Cell::Null };
    if raw.is_null() {
        return Cell::Null;
    }
    let ty = raw.type_info().name().to_ascii_uppercase();
    let v = match ty.as_str() {
        "BOOLEAN" => get!(row, i, bool).map(Cell::Bool),
        t if t.ends_with("UNSIGNED") => get!(row, i, u64).map(Cell::uint),
        "TINYINT" | "SMALLINT" | "INT" | "MEDIUMINT" | "BIGINT" => get!(row, i, i64).map(Cell::int),
        "YEAR" => get!(row, i, u16).map(|y| Cell::Int(y.into())),
        "FLOAT" => get!(row, i, f32).map(|v| Cell::float(v.into())),
        "DOUBLE" => get!(row, i, f64).map(Cell::float),
        "DECIMAL" => get!(row, i, rust_decimal::Decimal).map(|d| Cell::decimal(&d.to_string())),
        "DATE" => get!(row, i, chrono::NaiveDate).map(Cell::date),
        "DATETIME" => get!(row, i, chrono::NaiveDateTime).map(Cell::datetime),
        "TIMESTAMP" => get!(row, i, chrono::DateTime<chrono::Utc>).map(Cell::instant),
        "TIME" => get!(row, i, MySqlTime).map(|t| Cell::text(t.to_string())),
        "JSON" => get!(row, i, serde_json::Value).map(|j| Cell::text(j.to_string())),
        "BIT" => get!(row, i, u64).map(Cell::uint),
        _ => get!(row, i, String).map(Cell::Text).or_else(|| get!(row, i, Vec<u8>).map(|b| Cell::text_or_bytes(&b))),
    };
    // zero dates ('0000-00-00') and other values chrono can't hold come through as text
    v.or_else(|| row.try_get_unchecked::<Vec<u8>, _>(i).ok().map(|b| Cell::text_or_bytes(&b))).unwrap_or(Cell::Null)
}

fn lite_cell(row: &SqliteRow, i: usize) -> Cell {
    let Ok(raw) = row.try_get_raw(i) else { return Cell::Null };
    if raw.is_null() {
        return Cell::Null;
    }
    // the value's own storage class, whatever the column was declared as
    let ty = raw.type_info().name().to_ascii_uppercase();
    let v = match ty.as_str() {
        "INTEGER" | "BOOLEAN" => row.try_get_unchecked::<i64, _>(i).ok().map(Cell::int),
        "REAL" => row.try_get_unchecked::<f64, _>(i).ok().map(Cell::float),
        "BLOB" => row.try_get_unchecked::<Vec<u8>, _>(i).ok().map(|b| Cell::text_or_bytes(&b)),
        _ => row.try_get_unchecked::<String, _>(i).ok().map(Cell::Text),
    };
    v.unwrap_or(Cell::Null)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn intervals_read_like_postgres() {
        assert_eq!(interval_text(0, 0, 0), "00:00:00");
        // as PostgreSQL itself writes them: "1 mon", "1 day", "2 mons"
        assert_eq!(interval_text(1, 2, 3_723_000_000), "1 mon 2 days 01:02:03");
        assert_eq!(interval_text(2, 1, 0), "2 mons 1 day");
        assert_eq!(interval_text(0, 3, 0), "3 days");
    }

    #[tokio::test]
    async fn reads_a_sqlite_file() {
        let dir = std::env::temp_dir().join(format!("meebi-sqlite-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let file = dir.join("shop.db");
        let _ = std::fs::remove_file(&file);
        {
            let o = SqliteConnectOptions::new().filename(&file).create_if_missing(true);
            let mut c = o.connect().await.unwrap();
            c.execute("CREATE TABLE sales (id INTEGER, region TEXT, amount REAL, day DATE, big INTEGER, pic BLOB); \
                       INSERT INTO sales VALUES (1, 'North', 12.5, '2024-01-05', 9007199254740993, x'0102'), (2, NULL, 3, '2024-02-01', 2, NULL), (3, 'South', 1.25, NULL, 3, NULL);")
                .await
                .unwrap();
            c.close().await.unwrap();
        }
        let conn = DbConn { kind: DbKind::Sqlite, host: None, port: None, database: None, user: None, file: Some(file.to_string_lossy().into()), ssl: None };
        let mut c = connect(&conn, None).await.unwrap();
        let r = c.query("SELECT * FROM sales ORDER BY id", 2).await.unwrap();
        assert_eq!(r.columns.iter().map(|c| c.name.as_str()).collect::<Vec<_>>(), ["id", "region", "amount", "day", "big", "pic"]);
        assert_eq!(r.columns[3].ty, "DATE");
        assert!(r.truncated);
        assert_eq!(r.rows.len(), 2);
        assert_eq!(r.rows[0], vec![Cell::Int(1), Cell::text("North"), Cell::Num(12.5), Cell::text("2024-01-05"), Cell::text("9007199254740993"), Cell::text("0x0102")]);
        assert_eq!(r.rows[1][1], Cell::Null);
        // no rows still gives the headings
        let empty = c.query("SELECT * FROM (SELECT * FROM sales) AS q WHERE 1 = 0", 0).await.unwrap();
        assert_eq!(empty.columns.len(), 6);
        assert!(empty.rows.is_empty());
        let tables = c.query(&super::super::sql::list_tables_sql(DbKind::Sqlite, None), 100).await.unwrap();
        assert_eq!(tables.rows, vec![vec![Cell::Null, Cell::text("sales"), Cell::text("table"), Cell::Null]]);
        // read only: nothing can be changed
        assert!(c.query("DELETE FROM sales", 10).await.is_err());
        c.close().await;
        let _ = std::fs::remove_dir_all(&dir);
    }

    /// The binary NUMERIC PostgreSQL sends: digit count, weight, sign, scale, then base-10000 digits.
    fn wire(weight: i16, neg: bool, dscale: u16, digits: &[u16]) -> Vec<u8> {
        let mut b = Vec::new();
        for w in [digits.len() as u16, weight as u16, if neg { 0x4000 } else { 0 }, dscale] { b.extend(w.to_be_bytes()); }
        for d in digits { b.extend(d.to_be_bytes()); }
        b
    }

    #[test]
    fn writes_numerics_out_in_full() {
        // 12345678901234567890.1234567891: more digits than a 28-digit Decimal keeps
        assert_eq!(numeric_from_binary(&wire(4, false, 10, &[1234, 5678, 9012, 3456, 7890, 1234, 5678, 9100])).unwrap(), "12345678901234567890.1234567891");
        assert_eq!(numeric_from_binary(&wire(0, true, 3, &[5])).unwrap(), "-5.000");
        assert_eq!(numeric_from_binary(&wire(-1, true, 4, &[1])).unwrap(), "-0.0001");
        assert_eq!(numeric_from_binary(&wire(1, false, 0, &[1])).unwrap(), "10000");
        assert_eq!(numeric_from_binary(&wire(0, false, 0, &[])).unwrap(), "0");
        assert_eq!(numeric_from_binary(&[0, 0, 0, 0, 0xC0, 0, 0, 0]).unwrap(), "NaN");
    }
}
