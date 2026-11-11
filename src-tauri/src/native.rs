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
    let mut features = vec!["db", "http", "folder"];
    if crate::google::client_id().is_some() {
        features.push("google");
    }
    serde_json::json!({
        "os": std::env::consts::OS,
        "arch": std::env::consts::ARCH,
        "features": features,
        // the app's Google client ID (public), when it was built with one: turns Google Drive on
        "google": crate::google::client_id(),
    })
}

/// Opens a web, email or phone link with the program Windows has for it (the mail app for
/// `mailto:`), the way a browser would. The page can't do this itself: a `mailto:` link inside the
/// app's window goes nowhere. Anything other than http, https, mailto and tel is refused.
#[tauri::command]
pub fn open_external(url: String) -> Result<(), String> {
    let lower = url.trim_start().to_ascii_lowercase();
    let allowed = ["http://", "https://", "mailto:", "tel:"].iter().any(|p| lower.starts_with(p));
    if !allowed || url.chars().any(|c| c.is_control()) {
        return Err("Only web, email and phone links can be opened.".into());
    }
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        const CREATE_NO_WINDOW: u32 = 0x0800_0000;
        std::process::Command::new("rundll32")
            .args(["url.dll,FileProtocolHandler", &url])
            .creation_flags(CREATE_NO_WINDOW)
            .spawn()
            .map(|_| ())
            .map_err(|e| format!("Could not open the link: {e}"))
    }
    #[cfg(target_os = "macos")]
    {
        std::process::Command::new("open").arg(&url).spawn().map(|_| ()).map_err(|e| format!("Could not open the link: {e}"))
    }
    #[cfg(all(unix, not(target_os = "macos")))]
    {
        std::process::Command::new("xdg-open").arg(&url).spawn().map(|_| ()).map_err(|e| format!("Could not open the link: {e}"))
    }
}
