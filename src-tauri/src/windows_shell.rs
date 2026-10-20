// Windows integration: taskbar identity and jump list, recent files, and WebView2 settings that
// make the window behave like a program rather than a browser.

use std::path::Path;

use windows::core::{Interface, HSTRING, PCWSTR};
use windows::Win32::System::Com::StructuredStorage::PROPVARIANT;
use windows::Win32::Storage::EnhancedStorage::PKEY_Title;
use windows::Win32::System::Com::{CoCreateInstance, CLSCTX_INPROC_SERVER};
use windows::Win32::UI::Shell::Common::{IObjectArray, IObjectCollection};
use windows::Win32::UI::Shell::PropertiesSystem::IPropertyStore;
use windows::Win32::UI::Shell::{
    DestinationList, EnumerableObjectCollection, ICustomDestinationList, IShellLinkW, SHAddToRecentDocs,
    SetCurrentProcessExplicitAppUserModelID, ShellLink, KDC_RECENT, SHARD_PATHW,
};

/// Same id the installer gives the Start menu and desktop shortcuts, so the taskbar groups them
/// with the running window and shows its jump list.
pub fn set_app_id(id: &str) {
    unsafe {
        let _ = SetCurrentProcessExplicitAppUserModelID(&HSTRING::from(id));
    }
}

/// Right-click MeeBI on the taskbar or Start menu: recent files, plus New workbook, Open a file and
/// Open sample workbook.
pub fn build_jump_list(id: &str) {
    let _ = unsafe { try_build_jump_list(id) };
}

unsafe fn try_build_jump_list(id: &str) -> windows::core::Result<()> {
    let exe = std::env::current_exe().map_err(|_| windows::core::Error::empty())?;
    let exe = HSTRING::from(exe.as_os_str());
    let list: ICustomDestinationList = CoCreateInstance(&DestinationList, None, CLSCTX_INPROC_SERVER)?;
    list.SetAppID(&HSTRING::from(id))?;
    let mut slots = 0u32;
    let _removed: IObjectArray = list.BeginList(&mut slots)?;
    let _ = list.AppendKnownCategory(KDC_RECENT);

    let tasks: IObjectCollection = CoCreateInstance(&EnumerableObjectCollection, None, CLSCTX_INPROC_SERVER)?;
    for (title, arg) in [("New workbook", "--new"), ("Open a file…", "--open"), ("Open sample workbook", "--sample")] {
        let link: IShellLinkW = CoCreateInstance(&ShellLink, None, CLSCTX_INPROC_SERVER)?;
        link.SetPath(&exe)?;
        link.SetArguments(&HSTRING::from(arg))?;
        link.SetIconLocation(&exe, 0)?;
        link.SetDescription(&HSTRING::from(title))?;
        let store: IPropertyStore = link.cast()?;
        store.SetValue(&PKEY_Title, &PROPVARIANT::from(title))?;
        store.Commit()?;
        tasks.AddObject(&link)?;
    }
    let tasks: IObjectArray = tasks.cast()?;
    list.AddUserTasks(&tasks)?;
    list.CommitList()
}

/// Shows the file under Recent in the jump list and in Windows' recent files.
pub fn add_recent(path: &Path) {
    let wide = HSTRING::from(path.as_os_str());
    unsafe { SHAddToRecentDocs(SHARD_PATHW.0 as u32, Some(PCWSTR(wide.as_ptr()).0 as *const _)) };
}

/// Turn off browser behaviour that doesn't belong in a desktop program: F5 reloading the page,
/// Ctrl+F opening the browser's find bar, Ctrl+P printing the page, zooming the whole window with
/// Ctrl+wheel, and the status bar that shows link addresses. Copy, paste and undo keep working,
/// and MeeBI's own shortcuts still receive every key.
pub fn tune_webview(win: &tauri::WebviewWindow) {
    let _ = win.with_webview(|wv| unsafe {
        use webview2_com::Microsoft::Web::WebView2::Win32::{ICoreWebView2Settings3, ICoreWebView2Settings5};
        let Ok(core) = wv.controller().CoreWebView2() else { return };
        let Ok(settings) = core.Settings() else { return };
        let _ = settings.SetIsStatusBarEnabled(false);
        let _ = settings.SetIsZoomControlEnabled(false);
        let _ = settings.SetAreDevToolsEnabled(cfg!(debug_assertions));
        if let Ok(s3) = settings.cast::<ICoreWebView2Settings3>() {
            let _ = s3.SetAreBrowserAcceleratorKeysEnabled(false);
        }
        if let Ok(s5) = settings.cast::<ICoreWebView2Settings5>() {
            let _ = s5.SetIsPinchZoomEnabled(false);
        }
    });
}
