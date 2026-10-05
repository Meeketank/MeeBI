// Native features for the page.
//
// Most of MeeBI runs inside the page, including engines compiled to WebAssembly (DuckDB-WASM for
// large SQL queries, Pyodide for Python): their files are bundled into the app with the rest of
// the page, load from memory and work offline, so they need nothing from this file.
//
// Features that WebAssembly can't do, such as database drivers that talk to PostgreSQL, MySQL or
// SQL Server over the network, belong here as commands. To add one:
//   1. write `#[tauri::command] async fn your_command(...) -> Result<T, String>` in this file
//   2. list it in `generate_handler!` in lib.rs
//   3. call it from the page with `desktop.invoke('your_command', { ... })` (src/desktop.ts),
//      which is only there in the desktop app, so the website keeps its own path.

/// What the desktop shell offers, so the page can show or hide desktop-only features.
#[tauri::command]
pub fn native_info() -> serde_json::Value {
    serde_json::json!({
        "os": std::env::consts::OS,
        "arch": std::env::consts::ARCH,
        "features": ["db", "http", "folder"],
    })
}
