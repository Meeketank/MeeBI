// Database passwords. A password the user types is kept in memory until MeeBI closes; with
// "Remember password" it also goes into Windows Credential Manager (under "MeeBI" and the
// connection key), so a refresh next week needs no typing. Passwords never reach the workbook.

use std::collections::HashMap;
use std::sync::{Mutex, OnceLock};

const SERVICE: &str = "MeeBI";

fn session() -> &'static Mutex<HashMap<String, String>> {
    static S: OnceLock<Mutex<HashMap<String, String>>> = OnceLock::new();
    S.get_or_init(|| Mutex::new(HashMap::new()))
}

fn entry(key: &str) -> Option<keyring::Entry> {
    keyring::Entry::new(SERVICE, key).ok()
}

/// Called with the password the user just typed. `remember` decides whether it outlives MeeBI.
pub fn keep(key: &str, password: &str, remember: bool) -> Result<(), String> {
    session().lock().unwrap().insert(key.to_string(), password.to_string());
    let Some(e) = entry(key) else { return Ok(()) };
    if remember {
        e.set_password(password).map_err(|err| format!("Connected, but Windows wouldn't store the password: {err}"))
    } else {
        // unticking "Remember" forgets a password stored earlier
        let _ = e.delete_credential();
        Ok(())
    }
}

/// The password for a connection: typed this session, or stored in the credential manager.
pub fn lookup(key: &str) -> Option<String> {
    if let Some(p) = session().lock().unwrap().get(key) {
        return Some(p.clone());
    }
    let p = entry(key)?.get_password().ok()?;
    session().lock().unwrap().insert(key.to_string(), p.clone());
    Some(p)
}

/// The password to use for this call: the one just typed (and kept), else the stored one.
pub fn resolve(key: &str, typed: Option<String>, remember: Option<bool>) -> Result<Option<String>, String> {
    match typed.filter(|p| !p.is_empty()) {
        Some(p) => {
            if let Some(r) = remember {
                keep(key, &p, r)?;
            } else {
                session().lock().unwrap().insert(key.to_string(), p.clone());
            }
            Ok(Some(p))
        }
        None => Ok(lookup(key)),
    }
}
