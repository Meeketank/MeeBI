//! The CSV reader behind MeeBI's file import, in Rust compiled to WebAssembly.
//!
//! It splits the text exactly the way `parseCsvText` in src/io/csv.ts does (RFC 4180 quotes,
//! a quote only opens a field that is still empty, `\r`, `\n` and `\r\n` end a row) and, column
//! by column, reads plain numbers (`-12`, `3.50`) itself. Every other cell comes back as a code
//! into a list of the column's distinct strings, so the app types each distinct string once with
//! its own rules (dates, currency, percentages) instead of once per row.
//!
//! Output, little-endian, read by src/io/csvKernel.ts:
//!   u32 rows, u32 cols, u32 head_rows
//!   u32 row_len[rows]
//!   head grid: for each of the first head_rows rows, each field as u32 length + UTF-8 bytes
//!   then pad to 8, and for each column: u32 flags (1 numbers, 2 codes), u32 0,
//!     numbers: f64[rows - header]   (when flags & 1)
//!     codes:   u32[rows - header]   (when flags & 2; ABSENT, NUMBER or an index)
//!              u32 distinct, u32 end[distinct] (byte offsets into the strings), u32 bytes,
//!              the strings one after another, then pad to 8 (flags & 4: all ASCII)

/// FxHash (as in rustc): a multiply-rotate hash, much quicker than the default for short keys.
fn fx(bytes: &[u8]) -> u64 {
    const K: u64 = 0x51_7c_c1_b7_27_22_0a_95;
    let mut h = bytes.len() as u64;
    let mut chunks = bytes.chunks_exact(8);
    for c in &mut chunks { h = (h.rotate_left(5) ^ u64::from_le_bytes(c.try_into().unwrap())).wrapping_mul(K); }
    for &b in chunks.remainder() { h = (h.rotate_left(5) ^ b as u64).wrapping_mul(K); }
    h ^ (h >> 29)
}

pub const ABSENT: u32 = 0xFFFF_FFFF;
pub const NUMBER: u32 = 0xFFFF_FFFE;
/// rows kept as text for the app's own detection (date order, decimal comma), which reads 5,000
pub const HEAD_ROWS: usize = 5001;

struct Column {
    nums: Vec<f64>,
    codes: Vec<u32>,
    /// open addressing over the distinct strings: code + 1 per slot, 0 when empty
    slots: Vec<u32>,
    hashes: Vec<u64>,
    /// the distinct strings, one after another, and where each ends
    blob: Vec<u8>,
    ends: Vec<u32>,
    ascii: bool,
    /// a cell that is not a plain number has been seen (codes are needed)
    mixed: bool,
}

impl Column {
    fn new(filled_rows: usize) -> Column {
        Column { nums: vec![f64::NAN; filled_rows], codes: vec![ABSENT; filled_rows], slots: vec![0; 1024], hashes: Vec::new(), blob: Vec::new(), ends: Vec::new(), ascii: true, mixed: filled_rows > 0 }
    }
    fn push(&mut self, cell: &[u8]) {
        if let Some(x) = plain_number(cell) {
            self.nums.push(x);
            self.codes.push(NUMBER);
            return;
        }
        self.mixed = true;
        self.nums.push(f64::NAN);
        let h = fx(cell);
        let mut mask = self.slots.len() - 1;
        let mut at = (h as usize) & mask;
        let code = loop {
            let slot = self.slots[at];
            if slot == 0 {
                let c = self.ends.len() as u32;
                self.blob.extend_from_slice(cell);
                self.ends.push(self.blob.len() as u32);
                self.hashes.push(h);
                if self.ascii && !cell.is_ascii() { self.ascii = false; }
                self.slots[at] = c + 1;
                // keep the table at most half full
                if self.ends.len() * 2 > self.slots.len() {
                    let mut grown = vec![0u32; self.slots.len() * 2];
                    mask = grown.len() - 1;
                    for (k, &hk) in self.hashes.iter().enumerate() {
                        let mut j = (hk as usize) & mask;
                        while grown[j] != 0 { j = (j + 1) & mask; }
                        grown[j] = k as u32 + 1;
                    }
                    self.slots = grown;
                }
                break c;
            }
            let c = slot - 1;
            if self.hashes[c as usize] == h {
                let a = if c == 0 { 0 } else { self.ends[c as usize - 1] as usize };
                if &self.blob[a..self.ends[c as usize] as usize] == cell { break c; }
            }
            at = (at + 1) & mask;
        };
        self.codes.push(code);
    }
    fn absent(&mut self) {
        self.mixed = true;
        self.nums.push(f64::NAN);
        self.codes.push(ABSENT);
    }
}

/// `-12`, `3.50`, ` 7 ` read as the app reads them; None for anything else, and for codes with a
/// leading zero such as `00123`, which the app keeps as text.
pub fn plain_number(cell: &[u8]) -> Option<f64> {
    let mut a = 0;
    let mut b = cell.len();
    while a < b && (cell[a] == b' ' || cell[a] == b'\t') { a += 1; }
    while b > a && (cell[b - 1] == b' ' || cell[b - 1] == b'\t') { b -= 1; }
    let s = &cell[a..b];
    if s.is_empty() { return None; }
    let mut i = 0;
    if s[0] == b'-' { i = 1; }
    let int_start = i;
    while i < s.len() && s[i].is_ascii_digit() { i += 1; }
    if i == int_start { return None; }
    let mut dot = false;
    if i < s.len() && s[i] == b'.' {
        dot = true;
        i += 1;
        let frac = i;
        while i < s.len() && s[i].is_ascii_digit() { i += 1; }
        if i == frac { return None; }
    }
    if i != s.len() { return None; }
    // more than 15 digits before the point is an ID (card, order, tracking number): a number would lose
    // its last digits, so it stays text, every digit kept (the app's LONG_DIGITS)
    if s[int_start..].iter().take_while(|c| c.is_ascii_digit()).count() > 15 { return None; }
    // "0123" stays text in the app (a code or phone number); "0.5" and "-05" are numbers
    if s.len() >= 2 && s[0] == b'0' && s[1].is_ascii_digit() && !dot && !cell.iter().any(|&c| c == b',' || c == b'/' || c == b'-') {
        return None;
    }
    std::str::from_utf8(s).ok()?.parse::<f64>().ok()
}

/// Split CSV bytes and build the output described at the top of the file.
pub fn read_csv(text: &[u8], delim: u8, header_rows: usize) -> Vec<u8> {
    let mut row_lens: Vec<u32> = Vec::new();
    let mut head: Vec<Vec<Vec<u8>>> = Vec::new();
    let mut cols: Vec<Column> = Vec::new();
    // a first guess at the row count, so each column's arrays are allocated once
    let expect = text.iter().filter(|&&b| b == b'\n').count() + 1;
    // the fields of the row being read, one after another, and where each ends
    let mut buf: Vec<u8> = Vec::new();
    let mut ends: Vec<usize> = Vec::new();
    let mut field_start = 0usize;
    let mut quoted = false;

    let finish_row = |buf: &mut Vec<u8>, ends: &mut Vec<usize>, row_lens: &mut Vec<u32>, head: &mut Vec<Vec<Vec<u8>>>, cols: &mut Vec<Column>| {
        let r = row_lens.len();
        row_lens.push(ends.len() as u32);
        let field = |i: usize| &buf[if i == 0 { 0 } else { ends[i - 1] }..ends[i]];
        if r < HEAD_ROWS { head.push((0..ends.len()).map(|i| field(i).to_vec()).collect()); }
        if r >= header_rows {
            let data_rows_before = r - header_rows;
            while cols.len() < ends.len() {
                let mut col = Column::new(data_rows_before);
                col.nums.reserve(expect.saturating_sub(r));
                col.codes.reserve(expect.saturating_sub(r));
                cols.push(col);
            }
            for (c, col) in cols.iter_mut().enumerate() {
                if c < ends.len() { col.push(field(c)); } else { col.absent(); }
            }
        }
        buf.clear();
        ends.clear();
    };

    let n = text.len();
    let mut i = 0;
    while i < n {
        let ch = text[i];
        if quoted {
            if ch == b'"' {
                if i + 1 < n && text[i + 1] == b'"' { buf.push(b'"'); i += 1; } else { quoted = false; }
            } else {
                buf.push(ch);
            }
            i += 1;
            continue;
        }
        if ch == b'"' && buf.len() == field_start { quoted = true; i += 1; continue; }
        if ch == delim { ends.push(buf.len()); field_start = buf.len(); i += 1; continue; }
        if ch == b'\n' || ch == b'\r' {
            if ch == b'\r' && i + 1 < n && text[i + 1] == b'\n' { i += 1; }
            ends.push(buf.len());
            finish_row(&mut buf, &mut ends, &mut row_lens, &mut head, &mut cols);
            field_start = 0;
            i += 1;
            continue;
        }
        // a run of plain bytes goes in at once
        let mut j = i + 1;
        while j < n { let b = text[j]; if b == delim || b == b'\n' || b == b'\r' || b == b'"' { break; } j += 1; }
        buf.extend_from_slice(&text[i..j]);
        i = j;
    }
    if buf.len() != field_start || !ends.is_empty() {
        ends.push(buf.len());
        finish_row(&mut buf, &mut ends, &mut row_lens, &mut head, &mut cols);
    }

    let rows = row_lens.len();
    let data = rows.saturating_sub(header_rows);
    let mut out: Vec<u8> = Vec::with_capacity(16 + rows * 4 + cols.len() * data * 12);
    let u32le = |out: &mut Vec<u8>, x: u32| out.extend_from_slice(&x.to_le_bytes());
    u32le(&mut out, rows as u32);
    u32le(&mut out, cols.len() as u32);
    u32le(&mut out, head.len() as u32);
    for &l in &row_lens { u32le(&mut out, l); }
    for row in &head {
        for f in row { u32le(&mut out, f.len() as u32); out.extend_from_slice(f); }
    }
    let pad8 = |out: &mut Vec<u8>| while out.len() % 8 != 0 { out.push(0); };
    pad8(&mut out);
    for col in &cols {
        let has_codes = col.mixed;
        let flags = 1 | if has_codes { 2 } else { 0 } | if col.ascii { 4 } else { 0 };
        u32le(&mut out, flags);
        u32le(&mut out, 0);
        for &x in &col.nums { out.extend_from_slice(&x.to_le_bytes()); }
        if has_codes {
            for &c in &col.codes { u32le(&mut out, c); }
            u32le(&mut out, col.ends.len() as u32);
            for &e in &col.ends { u32le(&mut out, e); }
            u32le(&mut out, col.blob.len() as u32);
            out.extend_from_slice(&col.blob);
            pad8(&mut out);
        }
        debug_assert_eq!(col.nums.len(), data);
    }
    out
}

// ── WebAssembly exports: the app copies the text in, calls read, and reads the result out ──

static mut OUT: Vec<u8> = Vec::new();

#[no_mangle]
pub extern "C" fn csv_alloc(len: usize) -> *mut u8 {
    let mut v = Vec::<u8>::with_capacity(len.max(1));
    let p = v.as_mut_ptr();
    std::mem::forget(v);
    p
}

#[no_mangle]
pub unsafe extern "C" fn csv_dealloc(ptr: *mut u8, len: usize) {
    drop(Vec::from_raw_parts(ptr, 0, len.max(1)));
}

/// Read `len` bytes at `ptr`; returns the length of the output (see out_ptr).
#[no_mangle]
pub unsafe extern "C" fn csv_read(ptr: *const u8, len: usize, delim: u8, header_rows: u32) -> usize {
    let text = std::slice::from_raw_parts(ptr, len);
    let out = read_csv(text, delim, header_rows as usize);
    let n = out.len();
    OUT = out;
    n
}

#[no_mangle]
pub unsafe extern "C" fn csv_out_ptr() -> *const u8 {
    #[allow(static_mut_refs)]
    OUT.as_ptr()
}

#[no_mangle]
pub unsafe extern "C" fn csv_free_out() {
    OUT = Vec::new();
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn numbers() {
        assert_eq!(plain_number(b"12"), Some(12.0));
        assert_eq!(plain_number(b" -3.50 "), Some(-3.5));
        assert_eq!(plain_number(b"0.5"), Some(0.5));
        assert_eq!(plain_number(b"-05"), Some(-5.0));
        assert_eq!(plain_number(b"00123"), None);
        assert_eq!(plain_number(b"1,234"), None);
        assert_eq!(plain_number(b"1e5"), None);
        assert_eq!(plain_number(b"1234567890123456789"), None);
        assert_eq!(plain_number(b"123456789012345"), Some(123456789012345.0));
        assert_eq!(plain_number(b"."), None);
        assert_eq!(plain_number(b"5."), None);
        assert_eq!(plain_number(b""), None);
    }
    #[test]
    fn splits_like_the_app() {
        let out = read_csv(b"a,b\n1,\"x,y\"\n2,\"say \"\"hi\"\"\"\n\n3", b',', 1);
        let rd = |o: usize| u32::from_le_bytes(out[o..o + 4].try_into().unwrap());
        assert_eq!(rd(0), 5); // header, 2 rows, a blank row, the last row
        assert_eq!(rd(4), 2);
        assert_eq!((rd(12), rd(16), rd(20), rd(24), rd(28)), (2, 2, 2, 1, 1));
    }
}
