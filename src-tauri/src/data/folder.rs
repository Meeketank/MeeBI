// Folder queries: the desktop app reads the folder again on every refresh, so the user picks it once.
// Files go to the page in one binary message (much faster than JSON for spreadsheets):
//   u32 count, then per file: u32 name length, name (UTF-8), u32 data length, data. Little endian.

use std::path::{Path, PathBuf};

/// Kinds of file a folder query combines (FOLDER_EXT in src/io/sources.ts).
const EXTS: &[&str] = &["csv", "tsv", "txt", "xlsx", "xlsm", "xls", "ods", "json", "parquet"];
const MAX_TOTAL: u64 = 2_000_000_000;
const MAX_DEPTH: usize = 8;

pub fn wanted(p: &Path) -> bool {
    let name = p.file_name().and_then(|n| n.to_str()).unwrap_or("");
    if name.starts_with("~$") || name.starts_with('.') {
        return false;
    }
    p.extension().and_then(|e| e.to_str()).map(|e| EXTS.contains(&e.to_ascii_lowercase().as_str())).unwrap_or(false)
}

/// Every wanted file in the folder and its subfolders, in name order.
pub fn list(dir: &Path) -> Result<Vec<PathBuf>, String> {
    fn walk(d: &Path, depth: usize, out: &mut Vec<PathBuf>) -> std::io::Result<()> {
        for e in std::fs::read_dir(d)? {
            let e = e?;
            let p = e.path();
            let t = e.file_type()?;
            if t.is_dir() && depth < MAX_DEPTH && !p.file_name().and_then(|n| n.to_str()).unwrap_or("").starts_with('.') {
                walk(&p, depth + 1, out)?;
            } else if t.is_file() && wanted(&p) {
                out.push(p);
            }
        }
        Ok(())
    }
    if !dir.is_dir() {
        return Err(format!("The folder {} was not found. Pick it again.", dir.display()));
    }
    let mut out = Vec::new();
    walk(dir, 0, &mut out).map_err(|e| format!("Couldn't read {}: {e}", dir.display()))?;
    out.sort_by_key(|p| p.file_name().map(|n| n.to_string_lossy().to_lowercase()).unwrap_or_default());
    Ok(out)
}

pub fn pack(files: &[(String, Vec<u8>)]) -> Vec<u8> {
    let size: usize = files.iter().map(|(n, d)| 8 + n.len() + d.len()).sum();
    let mut out = Vec::with_capacity(4 + size);
    out.extend_from_slice(&(files.len() as u32).to_le_bytes());
    for (name, data) in files {
        out.extend_from_slice(&(name.len() as u32).to_le_bytes());
        out.extend_from_slice(name.as_bytes());
        out.extend_from_slice(&(data.len() as u32).to_le_bytes());
        out.extend_from_slice(data);
    }
    out
}

pub fn read(dir: &Path) -> Result<Vec<u8>, String> {
    let mut total = 0u64;
    let mut files = Vec::new();
    for p in list(dir)? {
        let len = std::fs::metadata(&p).map(|m| m.len()).unwrap_or(0);
        total += len;
        if total > MAX_TOTAL {
            return Err("The files in this folder add up to more than 2 GB. Use Big file for files this size, or narrow the folder.".into());
        }
        let data = std::fs::read(&p).map_err(|e| format!("Couldn't read {}: {e}", p.display()))?;
        files.push((p.file_name().map(|n| n.to_string_lossy().into_owned()).unwrap_or_default(), data));
    }
    Ok(pack(&files))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn picks_data_files() {
        assert!(wanted(Path::new("a/Sales 2024.CSV")));
        assert!(wanted(Path::new("b.parquet")));
        assert!(!wanted(Path::new("~$Book.xlsx")));
        assert!(!wanted(Path::new(".hidden.csv")));
        assert!(!wanted(Path::new("setup.exe")));
    }

    #[test]
    fn packs_files() {
        let b = pack(&[("a.csv".into(), b"x,y".to_vec()), ("é.txt".into(), vec![])]);
        assert_eq!(&b[0..4], &2u32.to_le_bytes());
        assert_eq!(&b[4..8], &5u32.to_le_bytes());
        assert_eq!(&b[8..13], b"a.csv");
        assert_eq!(&b[13..17], &3u32.to_le_bytes());
        assert_eq!(&b[17..20], b"x,y");
        assert_eq!(&b[20..24], &("é.txt".len() as u32).to_le_bytes());
        assert_eq!(b.len(), 24 + "é.txt".len() + 4);
    }

    #[test]
    fn reads_a_folder() {
        let dir = std::env::temp_dir().join(format!("meebi-folder-{}", std::process::id()));
        std::fs::create_dir_all(dir.join("sub")).unwrap();
        std::fs::write(dir.join("b.csv"), "a\n1").unwrap();
        std::fs::write(dir.join("sub").join("A.csv"), "a\n2").unwrap();
        std::fs::write(dir.join("notes.docx"), "x").unwrap();
        let names: Vec<_> = list(&dir).unwrap().iter().map(|p| p.file_name().unwrap().to_string_lossy().into_owned()).collect();
        assert_eq!(names, ["A.csv", "b.csv"]);
        assert_eq!(&read(&dir).unwrap()[0..4], &2u32.to_le_bytes());
        let _ = std::fs::remove_dir_all(&dir);
    }
}
