// Database values as the page receives them: plain JSON numbers, text, true/false or null.
// Whole numbers JavaScript can't hold exactly, and decimals with more digits than a double keeps,
// travel as text so nothing is rounded on the way; the page turns them into numbers by column type.
// Dates and times travel as ISO text in the computer's local time.

use chrono::{DateTime, Local, NaiveDate, NaiveDateTime, NaiveTime, Timelike, Utc};
use serde::Serialize;

/// Largest whole number a JavaScript number holds exactly (2^53 - 1).
const SAFE_INT: i64 = 9_007_199_254_740_991;
/// Bytes shown from a binary value before it is cut short.
const MAX_BYTES: usize = 256;

#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(untagged)]
pub enum Cell {
    Null,
    Bool(bool),
    Int(i64),
    Num(f64),
    Text(String),
}

impl Cell {
    pub fn int(v: i64) -> Cell {
        if (-SAFE_INT..=SAFE_INT).contains(&v) { Cell::Int(v) } else { Cell::Text(v.to_string()) }
    }

    pub fn uint(v: u64) -> Cell {
        if v <= SAFE_INT as u64 { Cell::Int(v as i64) } else { Cell::Text(v.to_string()) }
    }

    pub fn float(v: f64) -> Cell {
        if v.is_finite() { Cell::Num(v) } else { Cell::Null }
    }

    /// A decimal written out as text ("12.50", "-0.003"): a number when a double keeps every digit.
    pub fn decimal(s: &str) -> Cell {
        let t = s.trim();
        let digits = t.trim_start_matches(['-', '+']).chars().filter(|c| c.is_ascii_digit()).collect::<String>();
        let significant = digits.trim_start_matches('0').trim_end_matches('0').len();
        match t.parse::<f64>() {
            Ok(f) if f.is_finite() && significant <= 15 => Cell::Num(f),
            _ if t.is_empty() => Cell::Null,
            _ => Cell::Text(t.to_string()),
        }
    }

    pub fn text(s: impl Into<String>) -> Cell {
        Cell::Text(s.into())
    }

    /// Binary data as hex ("0x1F8B..."), cut short so a picture column can't flood the sheet.
    pub fn bytes(b: &[u8]) -> Cell {
        let mut s = String::with_capacity(2 + b.len().min(MAX_BYTES) * 2 + 3);
        s.push_str("0x");
        for x in b.iter().take(MAX_BYTES) {
            s.push_str(&format!("{x:02X}"));
        }
        if b.len() > MAX_BYTES {
            s.push_str("...");
        }
        Cell::Text(s)
    }

    /// Text from a column that may hold text or binary (MySQL reports some text as binary).
    pub fn text_or_bytes(b: &[u8]) -> Cell {
        match std::str::from_utf8(b).ok().and_then(|s| printable(s.to_string())) {
            Some(s) => Cell::Text(s),
            None => Cell::bytes(b),
        }
    }

    pub fn date(d: NaiveDate) -> Cell {
        Cell::Text(d.format("%Y-%m-%d").to_string())
    }

    pub fn time(t: NaiveTime) -> Cell {
        Cell::Text(fmt_time(t))
    }

    pub fn datetime(dt: NaiveDateTime) -> Cell {
        Cell::Text(format!("{}T{}", dt.date().format("%Y-%m-%d"), fmt_time(dt.time())))
    }

    /// A moment in time (timestamptz, datetimeoffset): shown in this computer's local time.
    pub fn instant(dt: DateTime<Utc>) -> Cell {
        Cell::datetime(dt.with_timezone(&Local).naive_local())
    }
}

fn fmt_time(t: NaiveTime) -> String {
    let ms = t.nanosecond() / 1_000_000;
    if ms == 0 { t.format("%H:%M:%S").to_string() } else { format!("{}.{ms:03}", t.format("%H:%M:%S")) }
}

/// Text from a driver that may not be text at all: kept only when it reads as text.
pub fn printable(s: String) -> Option<String> {
    if s.chars().all(|c| !c.is_control() || c == '\n' || c == '\r' || c == '\t') { Some(s) } else { None }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn whole_numbers_stay_exact() {
        assert_eq!(Cell::int(42), Cell::Int(42));
        assert_eq!(Cell::int(SAFE_INT), Cell::Int(SAFE_INT));
        assert_eq!(Cell::int(SAFE_INT + 1), Cell::Text("9007199254740992".into()));
        assert_eq!(Cell::int(i64::MIN), Cell::Text(i64::MIN.to_string()));
        assert_eq!(Cell::uint(u64::MAX), Cell::Text(u64::MAX.to_string()));
        assert_eq!(Cell::uint(7), Cell::Int(7));
    }

    #[test]
    fn decimals_keep_their_digits() {
        assert_eq!(Cell::decimal("12.50"), Cell::Num(12.5));
        assert_eq!(Cell::decimal("-0.003"), Cell::Num(-0.003));
        assert_eq!(Cell::decimal("1000000"), Cell::Num(1_000_000.0));
        assert_eq!(Cell::decimal("12345678901234567.89"), Cell::Text("12345678901234567.89".into()));
        assert_eq!(Cell::decimal("NaN"), Cell::Text("NaN".into()));
        assert_eq!(Cell::decimal(""), Cell::Null);
    }

    #[test]
    fn odd_floats_become_empty() {
        assert_eq!(Cell::float(f64::NAN), Cell::Null);
        assert_eq!(Cell::float(f64::INFINITY), Cell::Null);
        assert_eq!(Cell::float(1.25), Cell::Num(1.25));
    }

    #[test]
    fn dates_are_iso_text() {
        let d = NaiveDate::from_ymd_opt(2024, 3, 5).unwrap();
        assert_eq!(Cell::date(d), Cell::Text("2024-03-05".into()));
        let dt = d.and_hms_milli_opt(7, 8, 9, 120).unwrap();
        assert_eq!(Cell::datetime(dt), Cell::Text("2024-03-05T07:08:09.120".into()));
        assert_eq!(Cell::datetime(d.and_hms_opt(23, 0, 0).unwrap()), Cell::Text("2024-03-05T23:00:00".into()));
        assert_eq!(Cell::time(NaiveTime::from_hms_opt(9, 30, 0).unwrap()), Cell::Text("09:30:00".into()));
    }

    #[test]
    fn bytes_as_hex() {
        assert_eq!(Cell::bytes(&[0x1f, 0x8b]), Cell::Text("0x1F8B".into()));
        let big = vec![0u8; MAX_BYTES + 1];
        let Cell::Text(s) = Cell::bytes(&big) else { panic!() };
        assert!(s.ends_with("..."));
        assert_eq!(Cell::text_or_bytes(b"plain"), Cell::Text("plain".into()));
        assert_eq!(Cell::text_or_bytes(&[0xff, 0xfe]), Cell::Text("0xFFFE".into()));
    }

    #[test]
    fn serializes_as_plain_json() {
        let row = vec![Cell::Null, Cell::Bool(true), Cell::Int(3), Cell::Num(1.5), Cell::text("a")];
        assert_eq!(serde_json::to_string(&row).unwrap(), r#"[null,true,3,1.5,"a"]"#);
    }

    #[test]
    fn printable_rejects_binary() {
        assert_eq!(printable("ok\ttext".into()), Some("ok\ttext".into()));
        assert_eq!(printable("a\u{0}b".into()), None);
    }
}
