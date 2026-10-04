// Silent updates. A few seconds after MeeBI starts (and again every 6 hours) it asks the release
// page whether a newer version exists. If so, the new installer is downloaded in the background and
// checked against MeeBI's signing key, so only builds made by MeeBI's own release workflow are
// accepted. Nothing interrupts the user: the update installs quietly when they close MeeBI, and
// the page shows a small "Restart now" option for anyone who wants it right away.
// Offline, a check simply fails and is tried again later.

use std::sync::Mutex;
use std::time::Duration;

use tauri::{Emitter, Manager};
use tauri_plugin_updater::{Update, UpdaterExt};

const RECHECK: Duration = Duration::from_secs(6 * 60 * 60);

#[derive(Default)]
pub struct UpdateState {
    ready: Mutex<Option<(Update, Vec<u8>)>>,
}

#[derive(Clone, serde::Serialize)]
struct UpdateReady {
    version: String,
}

/// Whether this build was made with update settings (the release workflow adds them).
pub fn configured(config: &tauri::Config) -> bool {
    config.plugins.0.get("updater").and_then(|u| u.get("pubkey")).and_then(|k| k.as_str()).is_some_and(|k| !k.is_empty())
}

pub fn start(app: tauri::AppHandle) {
    // updates come only to the installed app, never to a copy built from source
    if cfg!(debug_assertions) {
        return;
    }
    tauri::async_runtime::spawn(async move {
        tokio_sleep(Duration::from_secs(8)).await;
        loop {
            let already = app.state::<UpdateState>().ready.lock().unwrap().is_some();
            if !already {
                check_and_download(&app).await;
            }
            tokio_sleep(RECHECK).await;
        }
    });
}

async fn tokio_sleep(d: Duration) {
    // tauri's runtime is tokio; a blocking sleep on a spawned blocking thread keeps us free of
    // extra dependencies
    let _ = tauri::async_runtime::spawn_blocking(move || std::thread::sleep(d)).await;
}

async fn check_and_download(app: &tauri::AppHandle) {
    let Ok(updater) = app.updater() else { return };
    let Ok(Some(update)) = updater.check().await else { return };
    let Ok(bytes) = update.download(|_, _| {}, || {}).await else { return };
    let version = update.version.clone();
    *app.state::<UpdateState>().ready.lock().unwrap() = Some((update, bytes));
    let _ = app.emit("meebi:update-ready", UpdateReady { version });
}

/// "Restart now": install the downloaded update and open MeeBI again afterwards.
#[tauri::command]
pub fn install_update_now(app: tauri::AppHandle) -> Result<(), String> {
    let Some((update, bytes)) = app.state::<UpdateState>().ready.lock().unwrap().take() else {
        return Err("No update is waiting.".into());
    };
    update.restart_after_install(true).install(bytes).map_err(|e| e.to_string())
}

/// MeeBI is closing: install a waiting update silently, without reopening the app.
pub fn install_on_exit(app: &tauri::AppHandle) {
    let waiting = app.state::<UpdateState>().ready.lock().unwrap().take();
    if let Some((update, bytes)) = waiting {
        let _ = update.restart_after_install(false).install(bytes);
    }
}
