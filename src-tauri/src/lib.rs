// MeeBI desktop: a native Windows program that shows the MeeBI interface in the system WebView2
// (the same engine as Microsoft Edge, already part of Windows 10 and 11). Everything the app needs
// is compiled into MeeBI.exe and served straight from memory: there is no local web server, no
// localhost port and nothing is downloaded at runtime. The only network use is the update check,
// which quietly does nothing when the computer is offline, and what the person asks for: data
// connectors, and Google Drive once they sign in (a one-off 127.0.0.1 port during sign-in only).
//
// What lives here, beside the window:
// - opening files: double-click in Explorer, "Open with", drag onto the icon, or the jump list
// - one MeeBI window: opening a second file sends it to the window already running
// - saving: native Save As dialog, files written straight to disk
// - updates: checked in the background, downloaded silently, installed when MeeBI closes
// - data connectors: databases, plain HTTP and folders for Get data (see `data/`)
// - Google Drive: sign-in through the web browser, kept in Windows Credential Manager (see `google.rs`)
// - a place for other native features: see `native.rs`

mod ai;
mod data;
mod files;
mod google;
mod native;
mod updates;
#[cfg(windows)]
mod windows_shell;

use std::path::PathBuf;
use std::sync::Mutex;

use tauri::{Emitter, Manager, RunEvent, WindowEvent};

pub const APP_ID: &str = "com.meeket.meebi";

/// Things that arrived before the page was ready to receive them.
#[derive(Default)]
pub struct Inbox {
    ready: bool,
    files: Vec<PathBuf>,
    actions: Vec<String>,
}

pub struct AppState {
    pub inbox: Mutex<Inbox>,
    /// set once the page has saved its work and agreed to close
    pub closing: Mutex<bool>,
}

/// Command-line switches used by the taskbar jump list.
fn action_from_arg(arg: &str) -> Option<&'static str> {
    match arg {
        "--new" => Some("new"),
        "--sample" => Some("sample"),
        "--open" => Some("open"),
        _ => None,
    }
}

/// Hand files and jump-list actions from a command line to the page (or queue them until it is ready).
fn deliver_args(app: &tauri::AppHandle, args: &[String], cwd: Option<&str>) {
    let state = app.state::<AppState>();
    let mut inbox = state.inbox.lock().unwrap();
    for arg in args {
        if let Some(action) = action_from_arg(arg) {
            if inbox.ready {
                let _ = app.emit("meebi:menu", action);
            } else {
                inbox.actions.push(action.to_string());
            }
            continue;
        }
        let mut path = PathBuf::from(arg);
        if path.is_relative() {
            if let Some(cwd) = cwd {
                path = PathBuf::from(cwd).join(path);
            }
        }
        if !files::is_openable(&path) || !path.is_file() {
            continue;
        }
        files::hand_out(&path);
        #[cfg(windows)]
        windows_shell::add_recent(&path);
        if inbox.ready {
            let _ = app.emit("meebi:open-path", path.to_string_lossy().to_string());
        } else {
            inbox.files.push(path);
        }
    }
}

pub(crate) fn focus_main(app: &tauri::AppHandle) {
    if let Some(win) = app.get_webview_window("main") {
        let _ = win.unminimize();
        let _ = win.show();
        let _ = win.set_focus();
    }
}

#[derive(serde::Serialize)]
struct Pending {
    files: Vec<String>,
    actions: Vec<String>,
}

/// Called once by the page when it has loaded: returns what was waiting and shows the window.
#[tauri::command]
fn page_ready(app: tauri::AppHandle, state: tauri::State<AppState>) -> Pending {
    let mut inbox = state.inbox.lock().unwrap();
    inbox.ready = true;
    let pending = Pending {
        files: inbox.files.drain(..).map(|p| p.to_string_lossy().to_string()).collect(),
        actions: inbox.actions.drain(..).collect(),
    };
    drop(inbox);
    if let Some(win) = app.get_webview_window("main") {
        if !win.is_visible().unwrap_or(true) {
            let _ = win.maximize();
            let _ = win.show();
            let _ = win.set_focus();
        }
    }
    pending
}

/// The page has saved everything and agrees to close.
#[tauri::command]
fn close_now(app: tauri::AppHandle, state: tauri::State<AppState>) {
    *state.closing.lock().unwrap() = true;
    app.exit(0);
}

#[tauri::command]
fn app_version(app: tauri::AppHandle) -> String {
    app.package_info().version.to_string()
}

pub fn run() {
    #[cfg(windows)]
    windows_shell::set_app_id(APP_ID);

    let app = tauri::Builder::default()
        // must be first: a second launch hands its command line to this one and exits
        .plugin(tauri_plugin_single_instance::init(|app, argv, cwd| {
            deliver_args(app, argv.get(1..).unwrap_or_default(), Some(&cwd));
            focus_main(app);
        }))
        .plugin(tauri_plugin_dialog::init())
        .manage(AppState { inbox: Mutex::new(Inbox::default()), closing: Mutex::new(false) })
        .manage(updates::UpdateState::default())
        .manage(ai::AiState::default())
        .invoke_handler(tauri::generate_handler![
            page_ready,
            close_now,
            app_version,
            files::read_file,
            files::save_file,
            files::pick_file,
            files::pick_folder,
            files::save_to_folder,
            updates::install_update_now,
            native::native_info,
            native::open_external,
            google::google_sign_in,
            google::google_refresh,
            google::google_sign_out,
            data::db_kinds,
            data::db_test,
            data::db_list_tables,
            data::db_query,
            data::db_cancel,
            data::db_pick_file,
            data::http_fetch,
            data::folder_pick,
            data::folder_read,
            ai::ai_status,
            ai::ai_install,
            ai::ai_plan,
        ])
        .setup(|app| {
            let handle = app.handle().clone();
            let args: Vec<String> = std::env::args().skip(1).collect();
            deliver_args(&handle, &args, None);

            #[cfg(windows)]
            {
                if let Some(win) = app.get_webview_window("main") {
                    windows_shell::tune_webview(&win);
                }
                windows_shell::build_jump_list(APP_ID);
            }

            // offline Q&A: see what is set up, and start the quiet download when that was the choice
            ai::on_start(&handle);

            // never keep the window hidden for long, even if the page fails to report in
            let h = handle.clone();
            std::thread::spawn(move || {
                std::thread::sleep(std::time::Duration::from_secs(4));
                if let Some(win) = h.get_webview_window("main") {
                    if !win.is_visible().unwrap_or(true) {
                        let _ = win.maximize();
                        let _ = win.show();
                    }
                }
            });

            // release builds carry the update settings (where to look, and the key updates must be
            // signed with); a copy built from source without them simply never updates
            if updates::configured(app.config()) {
                app.handle().plugin(tauri_plugin_updater::Builder::new().build())?;
                updates::start(handle);
            }
            Ok(())
        })
        .on_window_event(|window, event| {
            // let the page finish saving before the window goes away
            if let WindowEvent::CloseRequested { api, .. } = event {
                let app = window.app_handle();
                let state = app.state::<AppState>();
                let ready = state.inbox.lock().unwrap().ready;
                if ready && !*state.closing.lock().unwrap() {
                    api.prevent_close();
                    let _ = window.emit("meebi:closing", ());
                    // if the page doesn't answer, close anyway
                    let h = app.clone();
                    std::thread::spawn(move || {
                        std::thread::sleep(std::time::Duration::from_secs(3));
                        *h.state::<AppState>().closing.lock().unwrap() = true;
                        h.exit(0);
                    });
                }
            }
        })
        .build(tauri::generate_context!())
        .expect("MeeBI could not start");

    app.run(|handle, event| {
        if let RunEvent::Exit = event {
            // a downloaded update installs silently now that MeeBI is closing
            if updates::configured(handle.config()) {
                updates::install_on_exit(handle);
            }
        }
    });
}
