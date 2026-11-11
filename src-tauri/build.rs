// The page may call only the commands listed here, and only those its capability file
// (capabilities/main.json) allows.
const COMMANDS: &[&str] = &[
    "page_ready",
    "close_now",
    "app_version",
    "read_file",
    "save_file",
    "pick_file",
    "install_update_now",
    "native_info",
    "open_external",
    "google_sign_in",
    "google_refresh",
    "google_sign_out",
    "db_kinds",
    "db_test",
    "db_list_tables",
    "db_query",
    "db_cancel",
    "db_pick_file",
    "http_fetch",
    "folder_pick",
    "folder_read",
];

fn main() {
    // the desktop Google client is compiled in (see src/google.rs): rebuild when it changes
    println!("cargo:rerun-if-env-changed=MEEBI_GOOGLE_DESKTOP_CLIENT_ID");
    println!("cargo:rerun-if-env-changed=MEEBI_GOOGLE_DESKTOP_CLIENT_SECRET");
    tauri_build::try_build(tauri_build::Attributes::new().app_manifest(tauri_build::AppManifest::new().commands(COMMANDS)))
        .expect("failed to build the MeeBI desktop shell");
}
