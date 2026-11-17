// Reading files opened from Explorer and writing files the user saves.

use std::collections::HashSet;
use std::path::{Path, PathBuf};
use std::sync::Mutex;

use tauri::ipc::{InvokeBody, Request, Response};
use tauri_plugin_dialog::DialogExt;

/// Every kind of file the page can open (ALL_ACCEPT in src/ui/shell/fileActions.ts; a test keeps
/// the two lists the same, so a format the website opens also opens from Explorer and the jump list).
const OPENABLE: &[&str] = &[
    "meebi", "tank", "json",
    // spreadsheets and data files
    "xlsx", "xlsm", "xlsb", "xls", "xltx", "xltm", "xlt", "xlam", "xla", "ods", "ots", "fods", "numbers", "xml",
    "csv", "tsv", "txt", "prn", "dif", "slk", "sylk", "dbf", "wk1", "wk2", "wk3", "wk4", "wks", "wq1", "wq2",
    "wb1", "wb2", "wb3", "qpw", "123", "eth", "htm", "html", "parquet",
    // Power BI and Tableau files, and zipped projects
    "pbix", "pbit", "pbip", "bim", "twb", "twbx", "zip",
];

pub fn is_openable(path: &Path) -> bool {
    path.extension()
        .and_then(|e| e.to_str())
        .map(|e| OPENABLE.contains(&e.to_ascii_lowercase().as_str()))
        .unwrap_or(false)
}

/// Files the user chose this run: opened from Explorer, the command line or the Open dialog. The page
/// can read only these, so a script that got into the page can't read other files on the computer.
static HANDED_OUT: Mutex<Option<HashSet<PathBuf>>> = Mutex::new(None);

/// Note a file the user chose, so the page may read it.
pub fn hand_out(path: &Path) {
    HANDED_OUT.lock().unwrap().get_or_insert_with(HashSet::new).insert(path.to_path_buf());
}

fn was_handed_out(path: &Path) -> bool {
    HANDED_OUT.lock().unwrap().as_ref().map(|s| s.contains(path)).unwrap_or(false)
}

/// The bytes of a file the user opened (only the kinds of file MeeBI can open, and only files the
/// user chose).
#[tauri::command]
pub async fn read_file(path: String) -> Result<Response, String> {
    let p = PathBuf::from(&path);
    if !is_openable(&p) {
        return Err(format!("MeeBI can't open {path}"));
    }
    if !was_handed_out(&p) {
        return Err(format!("MeeBI opens only files you chose: open {path} from File > Open or Explorer"));
    }
    std::fs::read(&p).map(Response::new).map_err(|e| format!("Couldn't open {path}: {e}"))
}

/// The Windows Open dialog, for opening a file from the taskbar jump list.
#[tauri::command]
pub async fn pick_file(app: tauri::AppHandle) -> Option<String> {
    let mut dialog = app
        .dialog()
        .file()
        .set_title("Open")
        .add_filter("Workbooks and data", OPENABLE)
        .add_filter("All files", &["*"]);
    if let Some(dir) = dirs_documents() {
        dialog = dialog.set_directory(dir);
    }
    let path = dialog.blocking_pick_file()?.into_path().ok()?;
    hand_out(&path);
    #[cfg(windows)]
    crate::windows_shell::add_recent(&path);
    Some(path.to_string_lossy().to_string())
}

fn filter_for(ext: &str) -> (&'static str, Vec<&'static str>) {
    match ext {
        "meebi" => ("MeeBI workbook", vec!["meebi"]),
        "xlsx" => ("Excel workbook", vec!["xlsx"]),
        "csv" => ("CSV file", vec!["csv"]),
        "tsv" => ("Tab separated file", vec!["tsv"]),
        "zip" => ("Zip archive", vec!["zip"]),
        "pdf" => ("PDF document", vec!["pdf"]),
        "png" => ("PNG image", vec!["png"]),
        "json" => ("JSON file", vec!["json"]),
        "txt" => ("Text file", vec!["txt"]),
        _ => ("File", vec![]),
    }
}

fn header(request: &Request, name: &str) -> Option<String> {
    request.headers().get(name)?.to_str().ok().map(|v| {
        // the file name arrives percent-encoded so any language works in a header
        percent_decode(v)
    })
}

fn percent_decode(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            if let Some(b) = std::str::from_utf8(&bytes[i + 1..i + 3]).ok().and_then(|h| u8::from_str_radix(h, 16).ok()) {
                out.push(b);
                i += 3;
                continue;
            }
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// Shows the Windows Save As dialog and writes the bytes the page sent. Returns where the file
/// went, or nothing when the user cancelled.
#[tauri::command]
pub async fn save_file(app: tauri::AppHandle, request: Request<'_>) -> Result<Option<String>, String> {
    let name = header(&request, "x-file-name").unwrap_or_else(|| "MeeBI file".into());
    let data = match request.body() {
        InvokeBody::Raw(bytes) => bytes.clone(),
        InvokeBody::Json(_) => return Err("no file data".into()),
    };
    let ext = Path::new(&name).extension().and_then(|e| e.to_str()).unwrap_or("").to_ascii_lowercase();
    let (label, exts) = filter_for(&ext);
    let mut dialog = app.dialog().file().set_title("Save").set_file_name(&name);
    if !exts.is_empty() {
        dialog = dialog.add_filter(label, &exts);
    }
    if let Some(dir) = dirs_documents() {
        dialog = dialog.set_directory(dir);
    }
    let Some(target) = dialog.blocking_save_file() else { return Ok(None) };
    let path = target.into_path().map_err(|e| e.to_string())?;
    std::fs::write(&path, data).map_err(|e| format!("Couldn't save {}: {e}", path.display()))?;
    Ok(Some(path.to_string_lossy().to_string()))
}

/// The Windows folder picker, for automations that export into a folder.
#[tauri::command]
pub async fn pick_folder(app: tauri::AppHandle) -> Option<String> {
    let mut dialog = app.dialog().file().set_title("Choose a folder for exports");
    if let Some(dir) = dirs_documents() {
        dialog = dialog.set_directory(dir);
    }
    let path = dialog.blocking_pick_folder()?.into_path().ok()?;
    Some(path.to_string_lossy().to_string())
}

/// Exports an automation makes, and automatic backups, can only be these kinds of file.
const EXPORTABLE: &[&str] = &["pdf", "xlsx", "csv", "meebibackup"];

/// A plain file name (no folders in it) of a kind an automation can export.
fn export_name_ok(name: &str) -> bool {
    let p = Path::new(name);
    !name.is_empty()
        && !name.contains(['/', '\\', ':'])
        && name != "."
        && name != ".."
        && p.extension().and_then(|e| e.to_str()).map(|e| EXPORTABLE.contains(&e.to_ascii_lowercase().as_str())).unwrap_or(false)
}

/// Writes an automation's export (PDF, Excel or CSV) into a folder the user chose, with no
/// dialog. Returns the full path of the file.
#[tauri::command]
pub async fn save_to_folder(request: Request<'_>) -> Result<String, String> {
    let folder = header(&request, "x-folder").ok_or("no folder")?;
    let name = header(&request, "x-file-name").ok_or("no file name")?;
    if !export_name_ok(&name) {
        return Err(format!("MeeBI won't write {name}"));
    }
    let dir = PathBuf::from(&folder);
    if !dir.is_dir() {
        return Err(format!("The folder {folder} doesn't exist"));
    }
    let data = match request.body() {
        InvokeBody::Raw(bytes) => bytes.clone(),
        InvokeBody::Json(_) => return Err("no file data".into()),
    };
    let path = dir.join(&name);
    std::fs::write(&path, data).map_err(|e| format!("Couldn't save {}: {e}", path.display()))?;
    Ok(path.to_string_lossy().to_string())
}

fn dirs_documents() -> Option<PathBuf> {
    std::env::var_os("USERPROFILE").map(|p| PathBuf::from(p).join("Documents")).filter(|p| p.is_dir())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_only_files_handed_out() {
        let p = std::env::temp_dir().join("meebi-handed-out-test.csv");
        std::fs::write(&p, "a,b").unwrap();
        let other = std::env::temp_dir().join("meebi-not-handed-out.csv");
        std::fs::write(&other, "secret").unwrap();
        hand_out(&p);
        let rt = tauri::async_runtime::block_on(async {
            (read_file(p.to_string_lossy().to_string()).await.is_ok(), read_file(other.to_string_lossy().to_string()).await.is_err())
        });
        assert_eq!(rt, (true, true));
    }

    #[test]
    fn openable_extensions() {
        assert!(is_openable(Path::new("C:/a/Sales.XLSX")));
        assert!(is_openable(Path::new("book.meebi")));
        assert!(!is_openable(Path::new("setup.exe")));
        assert!(!is_openable(Path::new("noext")));
    }

    #[test]
    fn decodes_names() {
        assert_eq!(percent_decode("Q3%20sales%20%E2%82%B9.xlsx"), "Q3 sales ₹.xlsx");
        assert_eq!(percent_decode("plain.csv"), "plain.csv");
        assert_eq!(percent_decode("bad%2"), "bad%2");
    }

    #[test]
    fn export_names() {
        assert!(export_name_ok("Sales 06-10-2026.pdf"));
        assert!(export_name_ok("Book.XLSX"));
        assert!(export_name_ok("MeeBI backup (Monday).meebibackup"));
        assert!(!export_name_ok("../evil.csv"));
        assert!(!export_name_ok("C:evil.csv"));
        assert!(!export_name_ok("run.exe"));
        assert!(!export_name_ok(""));
    }
}
