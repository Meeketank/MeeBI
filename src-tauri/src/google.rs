// Google sign-in for the desktop app, so Google Drive works here the same as on the website: the
// start screen lists every MeeBI workbook in the person's Drive, and a file saved on one side is up
// to date on the other.
//
// Google does not let an app's own window host its sign-in page, so this uses Google's flow for
// installed apps (https://developers.google.com/identity/protocols/oauth2/native-app):
//   1. MeeBI listens on 127.0.0.1 on a random free port, for this one sign-in only
//   2. the person's web browser opens Google's sign-in page (where their Google account, passkeys
//      and 2-step verification already are)
//   3. Google sends the browser back to that local address with a one-time code
//   4. MeeBI swaps the code for tokens, proving with PKCE that it is the same program that started
//      the sign-in, and checks a random `state` so no other page can finish it
//
// What is kept: the long-lived "refresh token" goes into Windows Credential Manager (encrypted by
// Windows for this Windows user only) and nowhere else: never in a workbook, never in the page's
// storage. The page only ever receives the hour-long access token, which this file renews quietly.
// Signing out revokes the sign-in with Google and removes it from the computer.
//
// The permissions are the website's: openid, email, profile and drive.file (only files MeeBI
// creates or opens). The app's Google client ("Desktop app" type) must belong to the same Google
// Cloud project as the website's, so files opened on one are open to the other. It is set when the
// app is built, from MEEBI_GOOGLE_DESKTOP_CLIENT_ID (and MEEBI_GOOGLE_DESKTOP_CLIENT_SECRET, which
// Google issues to installed apps and does not treat as a secret). Without it the app hides Drive.

use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::OnceLock;
use std::time::{Duration, Instant};

use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use tokio::io::{AsyncReadExt, AsyncWriteExt};
use tokio::net::TcpListener;

const CLIENT_ID: Option<&str> = option_env!("MEEBI_GOOGLE_DESKTOP_CLIENT_ID");
const CLIENT_SECRET: Option<&str> = option_env!("MEEBI_GOOGLE_DESKTOP_CLIENT_SECRET");

const AUTH_URL: &str = "https://accounts.google.com/o/oauth2/v2/auth";
const TOKEN_URL: &str = "https://oauth2.googleapis.com/token";
const REVOKE_URL: &str = "https://oauth2.googleapis.com/revoke";
pub const SCOPES: &str = "openid email profile https://www.googleapis.com/auth/drive.file";
const DRIVE_SCOPE: &str = "https://www.googleapis.com/auth/drive.file";

/// How long MeeBI waits for the person to finish signing in in the browser.
const SIGN_IN_WAIT: Duration = Duration::from_secs(5 * 60);

/// Where the kept sign-in lives in Windows Credential Manager.
const SERVICE: &str = "MeeBI";
const KEY: &str = "google-drive:refresh-token";

/// The app's Google client ID, when the app was built with one.
pub fn client_id() -> Option<&'static str> {
    CLIENT_ID.map(str::trim).filter(|s| !s.is_empty())
}

/// What the page receives: the short-lived access token only (the names match Google's own).
#[derive(Serialize, Debug, PartialEq)]
pub struct GoogleToken {
    access_token: String,
    expires_in: u64,
    scope: String,
}

#[derive(Deserialize)]
struct TokenAnswer {
    access_token: Option<String>,
    expires_in: Option<u64>,
    refresh_token: Option<String>,
    scope: Option<String>,
    error: Option<String>,
    error_description: Option<String>,
}

// ── small helpers (no extra crates) ─────────────────────────────────────────

/// Base64url without padding, as PKCE and `state` use.
pub fn b64url(bytes: &[u8]) -> String {
    const T: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
    let mut out = String::with_capacity(bytes.len() * 4 / 3 + 2);
    for chunk in bytes.chunks(3) {
        let n = (chunk[0] as u32) << 16 | (*chunk.get(1).unwrap_or(&0) as u32) << 8 | *chunk.get(2).unwrap_or(&0) as u32;
        let take = chunk.len() + 1;
        for i in 0..take {
            out.push(T[((n >> (18 - 6 * i)) & 63) as usize] as char);
        }
    }
    out
}

/// The PKCE challenge Google checks the verifier against (S256).
pub fn pkce_challenge(verifier: &str) -> String {
    b64url(&Sha256::digest(verifier.as_bytes()))
}

fn random_token(len: usize) -> Result<String, String> {
    use ring::rand::{SecureRandom, SystemRandom};
    let mut buf = vec![0u8; len];
    SystemRandom::new().fill(&mut buf).map_err(|_| "unknown: Windows could not make a random number for the sign-in.".to_string())?;
    Ok(b64url(&buf))
}

/// Percent-encoding for a query string or form body.
pub fn enc(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for b in s.bytes() {
        match b {
            b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'-' | b'_' | b'.' | b'~' => out.push(b as char),
            _ => out.push_str(&format!("%{b:02X}")),
        }
    }
    out
}

fn dec(s: &str) -> String {
    let b = s.as_bytes();
    let mut out = Vec::with_capacity(b.len());
    let mut i = 0;
    while i < b.len() {
        match b[i] {
            b'+' => out.push(b' '),
            b'%' if i + 2 < b.len() => {
                match std::str::from_utf8(&b[i + 1..i + 3]).ok().and_then(|h| u8::from_str_radix(h, 16).ok()).ok_or(()) {
                    Ok(v) => {
                        out.push(v);
                        i += 2;
                    }
                    Err(_) => out.push(b'%'),
                }
            }
            c => out.push(c),
        }
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

fn form(pairs: &[(&str, &str)]) -> String {
    pairs.iter().map(|(k, v)| format!("{}={}", enc(k), enc(v))).collect::<Vec<_>>().join("&")
}

/// The query of the request line the browser sent back ("GET /?code=..&state=.. HTTP/1.1").
pub fn callback_params(request: &str) -> Option<Vec<(String, String)>> {
    let line = request.lines().next()?;
    let mut parts = line.split(' ');
    if parts.next()? != "GET" {
        return None;
    }
    let target = parts.next()?;
    let (path, query) = target.split_once('?').unwrap_or((target, ""));
    if path != "/" {
        return None;
    }
    Some(
        query
            .split('&')
            .filter(|p| !p.is_empty())
            .map(|p| {
                let (k, v) = p.split_once('=').unwrap_or((p, ""));
                (dec(k), dec(v))
            })
            .collect(),
    )
}

fn param<'a>(params: &'a [(String, String)], key: &str) -> Option<&'a str> {
    params.iter().find(|(k, _)| k == key).map(|(_, v)| v.as_str())
}

fn page(title: &str, text: &str) -> String {
    let body = format!(
        "<!doctype html><html lang=\"en\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>{title}</title>\
         <style>body{{font:15px/1.5 system-ui,sans-serif;background:#f8fafc;color:#0f172a;display:grid;place-items:center;min-height:100vh;margin:0}}\
         main{{background:#fff;border:1px solid #e2e8f0;border-radius:16px;padding:28px 32px;max-width:420px;text-align:center}}h1{{font-size:18px;margin:0 0 8px}}p{{margin:0;color:#475569}}</style></head>\
         <body><main><h1>{title}</h1><p>{text}</p></main></body></html>"
    );
    format!(
        "HTTP/1.1 200 OK\r\nContent-Type: text/html; charset=utf-8\r\nCache-Control: no-store\r\nReferrer-Policy: no-referrer\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{body}",
        body.len()
    )
}

fn client() -> Result<&'static reqwest::Client, String> {
    static C: OnceLock<reqwest::Client> = OnceLock::new();
    if let Some(c) = C.get() {
        return Ok(c);
    }
    crate::data::install_tls();
    let c = reqwest::Client::builder()
        .user_agent(concat!("MeeBI/", env!("CARGO_PKG_VERSION")))
        .connect_timeout(Duration::from_secs(20))
        .timeout(Duration::from_secs(60))
        .build()
        .map_err(|e| format!("unknown: {e}"))?;
    Ok(C.get_or_init(|| c))
}

async fn post_form(url: &str, body: String) -> Result<(u16, String), String> {
    let res = client()?
        .post(url)
        .header("Content-Type", "application/x-www-form-urlencoded")
        .body(body)
        .send()
        .await
        .map_err(|e| format!("offline: {e}"))?;
    let status = res.status().as_u16();
    let text = res.text().await.map_err(|e| format!("offline: {e}"))?;
    Ok((status, text))
}

fn entry() -> Result<keyring::Entry, String> {
    keyring::Entry::new(SERVICE, KEY).map_err(|e| format!("unknown: Windows Credential Manager is not available ({e})."))
}

/// Turns Google's token answer into what the page gets, keeping a new refresh token on the way.
fn take(answer: TokenAnswer) -> Result<GoogleToken, String> {
    if let Some(err) = answer.error {
        let kind = if err == "access_denied" { "access_denied" } else { "unknown" };
        return Err(format!("{kind}: {}", answer.error_description.unwrap_or(err)));
    }
    let access_token = answer.access_token.ok_or_else(|| "unknown: Google sent no access token.".to_string())?;
    let scope = answer.scope.unwrap_or_default();
    if !scope.is_empty() && !scope.split(' ').any(|s| s == DRIVE_SCOPE) {
        return Err("scope_denied: the Google Drive box was not ticked".into());
    }
    if let Some(rt) = answer.refresh_token.filter(|t| !t.is_empty()) {
        entry()?.set_password(&rt).map_err(|e| format!("unknown: signed in, but Windows wouldn't keep the sign-in ({e})."))?;
    }
    Ok(GoogleToken { access_token, expires_in: answer.expires_in.unwrap_or(3599), scope })
}

/// Only the newest sign-in may finish: starting another one ends the one before.
static ATTEMPT: AtomicU64 = AtomicU64::new(0);

/// Waits for the browser to come back with the one-time code (answering it with a short page).
async fn wait_for_code(listener: &TcpListener, state: &str, attempt: u64, wait: Duration) -> Result<String, String> {
    let started = Instant::now();
    loop {
        if ATTEMPT.load(Ordering::SeqCst) != attempt {
            return Err("popup_closed: a newer sign-in was started".into());
        }
        let left = wait.checked_sub(started.elapsed()).ok_or_else(|| "timed_out: ".to_string())?;
        // wake every second to notice a newer sign-in
        let Ok(accepted) = tokio::time::timeout(left.min(Duration::from_secs(1)), listener.accept()).await else { continue };
        let Ok((mut sock, _)) = accepted else { continue };
        let mut buf = vec![0u8; 8192];
        let n = match tokio::time::timeout(Duration::from_secs(10), sock.read(&mut buf)).await {
            Ok(Ok(n)) => n,
            _ => continue,
        };
        let request = String::from_utf8_lossy(&buf[..n]).into_owned();
        let Some(params) = callback_params(&request) else {
            // the browser also asks for /favicon.ico and the like
            let _ = sock.write_all(b"HTTP/1.1 404 Not Found\r\nContent-Length: 0\r\nConnection: close\r\n\r\n").await;
            continue;
        };
        if param(&params, "state") != Some(state) {
            let _ = sock.write_all(page("Sign-in not recognised", "This page did not come from the sign-in MeeBI started. Go back to MeeBI and try again.").as_bytes()).await;
            continue;
        }
        if let Some(err) = param(&params, "error") {
            let _ = sock.write_all(page("MeeBI was not connected", "You can close this tab and go back to MeeBI.").as_bytes()).await;
            let kind = if err == "access_denied" { "access_denied" } else { "unknown" };
            return Err(format!("{kind}: {err}"));
        }
        let Some(code) = param(&params, "code").map(str::to_string) else { continue };
        let _ = sock
            .write_all(page("Signed in to MeeBI", "Your Google Drive workbooks are on their way to MeeBI. You can close this tab and go back to the app.").as_bytes())
            .await;
        let _ = sock.flush().await;
        return Ok(code);
    }
}

// ── commands ────────────────────────────────────────────────────────────────

/// Opens Google's sign-in in the web browser and waits for it to come back to MeeBI.
#[tauri::command]
pub async fn google_sign_in(app: tauri::AppHandle, login_hint: Option<String>) -> Result<GoogleToken, String> {
    let client_id = client_id().ok_or_else(|| "not_configured: this copy of MeeBI was built without a Google client.".to_string())?;
    let attempt = ATTEMPT.fetch_add(1, Ordering::SeqCst) + 1;
    let listener = TcpListener::bind(("127.0.0.1", 0)).await.map_err(|e| format!("unknown: couldn't start the sign-in ({e})."))?;
    let port = listener.local_addr().map_err(|e| format!("unknown: {e}"))?.port();
    let redirect = format!("http://127.0.0.1:{port}");
    let verifier = random_token(48)?;
    let state = random_token(24)?;
    let mut url = format!(
        "{AUTH_URL}?client_id={}&redirect_uri={}&response_type=code&scope={}&code_challenge={}&code_challenge_method=S256&state={}&access_type=offline&prompt=consent&include_granted_scopes=false",
        enc(client_id),
        enc(&redirect),
        enc(SCOPES),
        enc(&pkce_challenge(&verifier)),
        enc(&state)
    );
    if let Some(hint) = login_hint.filter(|h| !h.trim().is_empty()) {
        url.push_str(&format!("&login_hint={}", enc(hint.trim())));
    }
    crate::native::open_external(url).map_err(|e| format!("unknown: {e}"))?;

    let code = wait_for_code(&listener, &state, attempt, SIGN_IN_WAIT).await?;
    drop(listener);
    crate::focus_main(&app);

    let mut pairs = vec![
        ("code", code.as_str()),
        ("client_id", client_id),
        ("redirect_uri", redirect.as_str()),
        ("grant_type", "authorization_code"),
        ("code_verifier", verifier.as_str()),
    ];
    if let Some(secret) = CLIENT_SECRET.filter(|s| !s.is_empty()) {
        pairs.push(("client_secret", secret));
    }
    let (_, text) = post_form(TOKEN_URL, form(&pairs)).await?;
    let answer: TokenAnswer = serde_json::from_str(&text).map_err(|_| "unknown: Google's answer could not be read.".to_string())?;
    take(answer)
}

/// A fresh access token from the kept sign-in. `None` when there is none, or Google no longer
/// accepts it (the person removed MeeBI from their Google account): the page then shows signed out.
#[tauri::command]
pub async fn google_refresh() -> Result<Option<GoogleToken>, String> {
    let Some(client_id) = client_id() else { return Ok(None) };
    let e = entry()?;
    let Ok(refresh) = e.get_password() else { return Ok(None) };
    let mut pairs = vec![("refresh_token", refresh.as_str()), ("client_id", client_id), ("grant_type", "refresh_token")];
    if let Some(secret) = CLIENT_SECRET.filter(|s| !s.is_empty()) {
        pairs.push(("client_secret", secret));
    }
    let (status, text) = post_form(TOKEN_URL, form(&pairs)).await?;
    let answer: TokenAnswer = serde_json::from_str(&text).map_err(|_| format!("offline: Google answered {status}"))?;
    if answer.error.as_deref() == Some("invalid_grant") {
        let _ = e.delete_credential();
        return Ok(None);
    }
    if status >= 500 {
        return Err(format!("offline: Google answered {status}"));
    }
    take(answer).map(Some)
}

/// Signs out: Google revokes MeeBI's access, and the kept sign-in is removed from this computer.
#[tauri::command]
pub async fn google_sign_out() -> Result<(), String> {
    let e = entry()?;
    if let Ok(refresh) = e.get_password() {
        // best effort: offline, the sign-in is still removed here
        let _ = post_form(REVOKE_URL, form(&[("token", refresh.as_str())])).await;
    }
    let _ = e.delete_credential();
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn base64url_matches_rfc4648() {
        assert_eq!(b64url(b""), "");
        assert_eq!(b64url(b"f"), "Zg");
        assert_eq!(b64url(b"fo"), "Zm8");
        assert_eq!(b64url(b"foo"), "Zm9v");
        assert_eq!(b64url(b"foobar"), "Zm9vYmFy");
        assert_eq!(b64url(&[0xfb, 0xff]), "-_8");
    }

    #[test]
    fn pkce_matches_the_rfc_7636_example() {
        assert_eq!(pkce_challenge("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk"), "E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM");
    }

    #[test]
    fn reads_the_callback() {
        let p = callback_params("GET /?state=abc&code=4%2F0Ab_x+y HTTP/1.1\r\nHost: 127.0.0.1\r\n\r\n").unwrap();
        assert_eq!(param(&p, "state"), Some("abc"));
        assert_eq!(param(&p, "code"), Some("4/0Ab_x y"));
        assert!(callback_params("GET /favicon.ico HTTP/1.1\r\n").is_none());
        assert!(callback_params("POST /?code=x HTTP/1.1\r\n").is_none());
    }

    #[test]
    fn encodes_forms() {
        assert_eq!(enc("a b/c"), "a%20b%2Fc");
        assert_eq!(form(&[("k", "v&w")]), "k=v%26w");
        assert_eq!(dec("100%"), "100%");
    }

    async fn browser(port: u16, path: &str) -> String {
        let mut c = tokio::net::TcpStream::connect(("127.0.0.1", port)).await.unwrap();
        c.write_all(format!("GET {path} HTTP/1.1\r\nHost: 127.0.0.1\r\n\r\n").as_bytes()).await.unwrap();
        let mut out = String::new();
        c.read_to_string(&mut out).await.unwrap();
        out
    }

    #[tokio::test]
    async fn waits_for_the_browser() {
        let l = TcpListener::bind(("127.0.0.1", 0)).await.unwrap();
        let port = l.local_addr().unwrap().port();
        let attempt = ATTEMPT.fetch_add(1, Ordering::SeqCst) + 1;
        let waiting = tokio::spawn(async move { wait_for_code(&l, "s3cret", attempt, Duration::from_secs(20)).await });
        assert!(browser(port, "/favicon.ico").await.starts_with("HTTP/1.1 404"));
        assert!(browser(port, "/?state=wrong&code=evil").await.contains("not recognised"));
        assert!(browser(port, "/?state=s3cret&code=4%2Fgood").await.contains("Signed in to MeeBI"));
        assert_eq!(waiting.await.unwrap().unwrap(), "4/good");

        // run one after the other: a new sign-in ends the one before, as in the app
        let l = TcpListener::bind(("127.0.0.1", 0)).await.unwrap();
        let port = l.local_addr().unwrap().port();
        let attempt = ATTEMPT.fetch_add(1, Ordering::SeqCst) + 1;
        let waiting = tokio::spawn(async move { wait_for_code(&l, "s", attempt, Duration::from_secs(20)).await });
        browser(port, "/?state=s&error=access_denied").await;
        assert!(waiting.await.unwrap().unwrap_err().starts_with("access_denied"));
        let l2 = TcpListener::bind(("127.0.0.1", 0)).await.unwrap();
        let attempt = ATTEMPT.load(Ordering::SeqCst);
        assert!(wait_for_code(&l2, "s", attempt, Duration::from_millis(300)).await.unwrap_err().starts_with("timed_out"));
    }

    #[test]
    fn refuses_a_token_without_drive() {
        let a = TokenAnswer { access_token: Some("t".into()), expires_in: Some(3600), refresh_token: None, scope: Some("openid email".into()), error: None, error_description: None };
        assert!(take(a).unwrap_err().starts_with("scope_denied"));
        let b = TokenAnswer { access_token: None, expires_in: None, refresh_token: None, scope: None, error: Some("access_denied".into()), error_description: None };
        assert!(take(b).unwrap_err().starts_with("access_denied"));
    }
}
