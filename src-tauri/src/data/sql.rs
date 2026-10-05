// Connection details as the page sends them, and the small pieces of SQL text each database needs.

use serde::Deserialize;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum DbKind {
    Postgres,
    Mysql,
    Sqlserver,
    Sqlite,
}

/// `DbConnection` in src/engine/queries.ts.
#[derive(Debug, Clone, Deserialize)]
pub struct DbConn {
    pub kind: DbKind,
    pub host: Option<String>,
    pub port: Option<f64>,
    pub database: Option<String>,
    pub user: Option<String>,
    pub file: Option<String>,
    pub ssl: Option<bool>,
}

impl DbConn {
    pub fn host(&self) -> String {
        self.host.as_deref().map(str::trim).filter(|h| !h.is_empty()).unwrap_or("localhost").to_string()
    }

    pub fn port(&self) -> Result<Option<u16>, String> {
        match self.port {
            None => Ok(None),
            Some(p) if p.fract() == 0.0 && (1.0..=65535.0).contains(&p) => Ok(Some(p as u16)),
            Some(p) => Err(format!("{p} is not a port number. Ports go from 1 to 65535.")),
        }
    }

    pub fn database(&self) -> Option<&str> {
        self.database.as_deref().map(str::trim).filter(|d| !d.is_empty())
    }

    pub fn user(&self) -> Option<&str> {
        self.user.as_deref().map(str::trim).filter(|u| !u.is_empty())
    }

    pub fn ssl(&self) -> bool {
        self.ssl.unwrap_or(false)
    }

    /// Same text as `connectionKey` in src/io/databases.ts: the name the password is kept under.
    pub fn key(&self) -> String {
        let s = |o: &Option<String>| o.clone().unwrap_or_default();
        match self.kind {
            DbKind::Sqlite => format!("sqlite:{}", s(&self.file)),
            k => {
                let port = self.port.map(|p| if p.fract() == 0.0 { format!("{}", p as i64) } else { p.to_string() }).unwrap_or_default();
                format!("{}://{}@{}:{}/{}", kind_name(k), s(&self.user), s(&self.host), port, s(&self.database))
            }
        }
    }
}

pub fn kind_name(k: DbKind) -> &'static str {
    match k {
        DbKind::Postgres => "postgres",
        DbKind::Mysql => "mysql",
        DbKind::Sqlserver => "sqlserver",
        DbKind::Sqlite => "sqlite",
    }
}

/// A table or column name quoted for the database.
pub fn quote_ident(kind: DbKind, name: &str) -> String {
    match kind {
        DbKind::Mysql => format!("`{}`", name.replace('`', "``")),
        DbKind::Sqlserver => format!("[{}]", name.replace(']', "]]")),
        _ => format!("\"{}\"", name.replace('"', "\"\"")),
    }
}

/// A text value quoted for SQL ('O''Brien'). MySQL also treats a backslash as an escape.
pub fn quote_literal(kind: DbKind, s: &str) -> String {
    let mut t = s.replace('\'', "''");
    if kind == DbKind::Mysql {
        t = t.replace('\\', "\\\\");
    }
    format!("'{t}'")
}

/// The SQL as the user wrote it, without the trailing semicolons a wrapping query can't take.
pub fn clean_sql(sql: &str) -> Result<String, String> {
    let t = sql.trim().trim_end_matches(|c: char| c == ';' || c.is_whitespace());
    if t.is_empty() { Err("There is no SQL to run.".into()) } else { Ok(t.to_string()) }
}

/// "PostgreSQL 16.2 on x86_64-pc-linux-gnu, compiled by ..." becomes "PostgreSQL 16.2".
pub fn short_version(kind: DbKind, raw: &str) -> String {
    let raw = raw.trim();
    match kind {
        DbKind::Postgres => raw.split_whitespace().take(2).collect::<Vec<_>>().join(" "),
        DbKind::Mysql => {
            let v = raw.split('-').next().unwrap_or(raw);
            if raw.to_ascii_lowercase().contains("mariadb") { format!("MariaDB {v}") } else { format!("MySQL {v}") }
        }
        DbKind::Sqlserver => format!("SQL Server {raw}"),
        DbKind::Sqlite => format!("SQLite {raw}"),
    }
}

pub fn version_sql(kind: DbKind) -> &'static str {
    match kind {
        DbKind::Postgres => "SELECT version()",
        DbKind::Mysql => "SELECT VERSION()",
        DbKind::Sqlserver => "SELECT CAST(SERVERPROPERTY('ProductVersion') AS nvarchar(128))",
        DbKind::Sqlite => "SELECT sqlite_version()",
    }
}

/// Tables and views the user can read: schema, name, kind (table or view), estimated rows.
pub fn list_tables_sql(kind: DbKind, database: Option<&str>) -> String {
    match kind {
        DbKind::Postgres => "SELECT n.nspname::text, c.relname::text, CASE WHEN c.relkind IN ('v', 'm') THEN 'view' ELSE 'table' END, \
             CASE WHEN c.reltuples >= 0 THEN c.reltuples::float8 END \
             FROM pg_class c JOIN pg_namespace n ON n.oid = c.relnamespace \
             WHERE c.relkind IN ('r', 'v', 'm', 'p', 'f') AND n.nspname NOT IN ('pg_catalog', 'information_schema') \
             AND n.nspname NOT LIKE 'pg\\_toast%' AND has_table_privilege(c.oid, 'SELECT') ORDER BY 1, 2"
            .to_string(),
        DbKind::Mysql => {
            let filter = match database {
                Some(db) => format!("TABLE_SCHEMA = {}", quote_literal(kind, db)),
                None => "TABLE_SCHEMA NOT IN ('mysql', 'information_schema', 'performance_schema', 'sys')".to_string(),
            };
            format!(
                "SELECT CAST(TABLE_SCHEMA AS CHAR), CAST(TABLE_NAME AS CHAR), CASE WHEN TABLE_TYPE = 'VIEW' THEN 'view' ELSE 'table' END, \
                 CAST(TABLE_ROWS AS SIGNED) FROM information_schema.TABLES WHERE {filter} ORDER BY 1, 2"
            )
        }
        DbKind::Sqlserver => "SELECT s.name, o.name, CASE WHEN o.type = 'V' THEN 'view' ELSE 'table' END, \
             (SELECT CAST(SUM(p.rows) AS bigint) FROM sys.partitions p WHERE p.object_id = o.object_id AND p.index_id IN (0, 1)) \
             FROM sys.objects o JOIN sys.schemas s ON s.schema_id = o.schema_id \
             WHERE o.type IN ('U', 'V') AND o.is_ms_shipped = 0 ORDER BY 1, 2"
            .to_string(),
        DbKind::Sqlite => "SELECT NULL, name, type, NULL FROM sqlite_master WHERE type IN ('table', 'view') AND name NOT LIKE 'sqlite\\_%' ESCAPE '\\' ORDER BY name"
            .to_string(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn conn(kind: DbKind) -> DbConn {
        DbConn { kind, host: Some("db.local".into()), port: Some(5432.0), database: Some("shop".into()), user: Some("ana".into()), file: None, ssl: None }
    }

    #[test]
    fn keys_match_the_page() {
        assert_eq!(conn(DbKind::Postgres).key(), "postgres://ana@db.local:5432/shop");
        let mut c = conn(DbKind::Mysql);
        c.port = None;
        assert_eq!(c.key(), "mysql://ana@db.local:/shop");
        let lite = DbConn { kind: DbKind::Sqlite, host: None, port: None, database: None, user: None, file: Some("C:\\data\\a.db".into()), ssl: None };
        assert_eq!(lite.key(), "sqlite:C:\\data\\a.db");
    }

    #[test]
    fn ports_are_checked() {
        let mut c = conn(DbKind::Postgres);
        assert_eq!(c.port().unwrap(), Some(5432));
        c.port = Some(70000.0);
        assert!(c.port().is_err());
        c.port = Some(1.5);
        assert!(c.port().is_err());
    }

    #[test]
    fn quoting() {
        assert_eq!(quote_ident(DbKind::Postgres, "my \"t\""), "\"my \"\"t\"\"\"");
        assert_eq!(quote_ident(DbKind::Sqlite, "a"), "\"a\"");
        assert_eq!(quote_ident(DbKind::Mysql, "a`b"), "`a``b`");
        assert_eq!(quote_ident(DbKind::Sqlserver, "a]b"), "[a]]b]");
        assert_eq!(quote_literal(DbKind::Postgres, "O'Brien"), "'O''Brien'");
        assert_eq!(quote_literal(DbKind::Mysql, "a\\'b"), "'a\\\\''b'");
    }

    #[test]
    fn cleans_sql() {
        assert_eq!(clean_sql("  SELECT 1 ;; \n").unwrap(), "SELECT 1");
        assert!(clean_sql(" ; ").is_err());
    }

    #[test]
    fn versions() {
        assert_eq!(short_version(DbKind::Postgres, "PostgreSQL 16.2 on x86_64-pc-linux-gnu, compiled by gcc"), "PostgreSQL 16.2");
        assert_eq!(short_version(DbKind::Mysql, "8.0.36-0ubuntu0.22.04.1"), "MySQL 8.0.36");
        assert_eq!(short_version(DbKind::Mysql, "10.11.6-MariaDB-0+deb12u1"), "MariaDB 10.11.6");
        assert_eq!(short_version(DbKind::Sqlite, "3.45.0"), "SQLite 3.45.0");
    }

    #[test]
    fn mysql_tables_filter_by_database() {
        assert!(list_tables_sql(DbKind::Mysql, Some("sh'op")).contains("TABLE_SCHEMA = 'sh''op'"));
        assert!(list_tables_sql(DbKind::Mysql, None).contains("NOT IN"));
    }
}
