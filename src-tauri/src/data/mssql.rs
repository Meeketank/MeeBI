// SQL Server through tiberius, using Windows' own TLS. With no user name MeeBI signs in as the
// Windows user (like "Windows Authentication" in SSMS). A server written as SERVER\INSTANCE is
// found through the SQL Server Browser.

use std::time::Duration;

use futures_util::TryStreamExt;
use tiberius::{AuthMethod, Client, ColumnData, ColumnType, Config, EncryptionLevel, FromSql, QueryItem, SqlBrowser};
use tokio::net::TcpStream;
use tokio_util::compat::{Compat, TokioAsyncWriteCompatExt};

use super::sql::DbConn;
use super::values::Cell;
use super::{ColumnInfo, QueryResult};

pub struct Conn(Client<Compat<TcpStream>>);

fn err(e: tiberius::error::Error) -> String {
    match e {
        tiberius::error::Error::Server(t) => t.message().to_string(),
        tiberius::error::Error::Io { message, .. } => format!("Couldn't reach the server: {message}"),
        other => other.to_string(),
    }
}

pub async fn connect(c: &DbConn, password: Option<&str>) -> Result<Conn, String> {
    let mut cfg = Config::new();
    let host = c.host();
    match host.split_once('\\') {
        Some((h, instance)) => {
            cfg.host(h);
            cfg.instance_name(instance);
        }
        None => cfg.host(&host),
    }
    if let Some(p) = c.port()? {
        cfg.port(p);
    }
    if let Some(d) = c.database() {
        cfg.database(d);
    }
    cfg.application_name("MeeBI");
    match c.user() {
        Some(u) => cfg.authentication(AuthMethod::sql_server(u, password.unwrap_or(""))),
        None => cfg.authentication(AuthMethod::Integrated),
    }
    if c.ssl() {
        cfg.encryption(EncryptionLevel::Required);
    } else {
        // the sign-in is still encrypted; most servers use their own self-made certificate for it
        cfg.encryption(EncryptionLevel::Off);
        cfg.trust_cert();
    }
    let go = async {
        let tcp = TcpStream::connect_named(&cfg).await.map_err(err)?;
        tcp.set_nodelay(true).map_err(|e| e.to_string())?;
        Client::connect(cfg.clone(), tcp.compat_write()).await.map_err(err)
    };
    match tokio::time::timeout(Duration::from_secs(20), go).await {
        Ok(r) => r.map(Conn),
        Err(_) => Err("The server didn't answer within 20 seconds. Check the server name and port, and that SQL Server allows TCP connections.".into()),
    }
}

pub fn type_name(t: ColumnType) -> &'static str {
    match t {
        ColumnType::Null => "null",
        ColumnType::Bit | ColumnType::Bitn => "bit",
        ColumnType::Int1 => "tinyint",
        ColumnType::Int2 => "smallint",
        ColumnType::Int4 | ColumnType::Intn => "int",
        ColumnType::Int8 => "bigint",
        ColumnType::Float4 => "real",
        ColumnType::Float8 | ColumnType::Floatn => "float",
        ColumnType::Money | ColumnType::Money4 => "money",
        ColumnType::Decimaln => "decimal",
        ColumnType::Numericn => "numeric",
        ColumnType::Datetime4 => "smalldatetime",
        ColumnType::Datetime | ColumnType::Datetimen => "datetime",
        ColumnType::Daten => "date",
        ColumnType::Timen => "time",
        ColumnType::Datetime2 => "datetime2",
        ColumnType::DatetimeOffsetn => "datetimeoffset",
        ColumnType::Guid => "uniqueidentifier",
        ColumnType::BigVarBin | ColumnType::BigBinary | ColumnType::Image => "varbinary",
        ColumnType::BigVarChar | ColumnType::BigChar | ColumnType::Text => "varchar",
        ColumnType::NVarchar | ColumnType::NChar | ColumnType::NText => "nvarchar",
        ColumnType::Xml => "xml",
        ColumnType::Udt => "udt",
        ColumnType::SSVariant => "sql_variant",
    }
}

fn cell(d: &ColumnData<'static>) -> Cell {
    let v = match d {
        ColumnData::U8(v) => v.map(|x| Cell::Int(x.into())),
        ColumnData::I16(v) => v.map(|x| Cell::Int(x.into())),
        ColumnData::I32(v) => v.map(|x| Cell::Int(x.into())),
        ColumnData::I64(v) => v.map(Cell::int),
        ColumnData::F32(v) => v.map(|x| Cell::float(x.into())),
        ColumnData::F64(v) => v.map(Cell::float),
        ColumnData::Bit(v) => v.map(Cell::Bool),
        ColumnData::String(v) => v.as_ref().map(|s| Cell::text(s.as_ref())),
        ColumnData::Guid(v) => v.map(|g| Cell::text(g.to_string())),
        ColumnData::Binary(v) => v.as_ref().map(|b| Cell::bytes(b)),
        ColumnData::Numeric(v) => v.map(|n| Cell::decimal(&n.to_string())),
        ColumnData::Xml(v) => v.as_ref().map(|x| Cell::text(x.to_string())),
        ColumnData::DateTime(_) | ColumnData::SmallDateTime(_) | ColumnData::DateTime2(_) => {
            chrono::NaiveDateTime::from_sql(d).ok().flatten().map(Cell::datetime)
        }
        ColumnData::Date(_) => chrono::NaiveDate::from_sql(d).ok().flatten().map(Cell::date),
        ColumnData::Time(_) => chrono::NaiveTime::from_sql(d).ok().flatten().map(Cell::time),
        ColumnData::DateTimeOffset(_) => chrono::DateTime::<chrono::Utc>::from_sql(d).ok().flatten().map(Cell::instant),
    };
    v.unwrap_or(Cell::Null)
}

impl Conn {
    pub async fn close(self) {
        let _ = self.0.close().await;
    }

    /// Run one batch and return the first result set: its columns and at most `limit` rows.
    pub async fn query(&mut self, sql: &str, limit: usize) -> Result<QueryResult, String> {
        let mut stream = self.0.simple_query(sql).await.map_err(err)?;
        let mut columns: Vec<ColumnInfo> = Vec::new();
        let mut rows: Vec<Vec<Cell>> = Vec::new();
        let mut truncated = false;
        let mut seen = false;
        while let Some(item) = stream.try_next().await.map_err(err)? {
            match item {
                QueryItem::Metadata(m) => {
                    if seen {
                        break;
                    }
                    seen = true;
                    columns = m.columns().iter().map(|c| ColumnInfo { name: c.name().to_string(), ty: type_name(c.column_type()).to_string() }).collect();
                }
                QueryItem::Row(r) => {
                    if rows.len() >= limit {
                        truncated = true;
                        break;
                    }
                    rows.push(r.cells().map(|(_, d)| cell(d)).collect());
                }
            }
        }
        drop(stream);
        if truncated {
            // stop the server sending the rest
            let _ = self.0.cancel_query().await;
        }
        Ok(QueryResult { columns, rows, truncated })
    }
}
