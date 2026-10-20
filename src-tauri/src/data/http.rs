// Plain HTTP for the REST, GraphQL and OData connectors. A web page can only read APIs that allow
// other websites (CORS); the desktop app asks the API directly, like Power BI Desktop does. It goes
// through the system proxy and trusts the certificates Windows trusts.

use std::collections::HashMap;
use std::sync::OnceLock;
use std::time::Duration;

use serde::Serialize;

/// The most text one response may bring back (a bigger download belongs in a file).
const MAX_BYTES: usize = 512 * 1024 * 1024;

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct HttpResponse {
    pub status: u16,
    pub status_text: String,
    pub headers: HashMap<String, String>,
    pub text: String,
}

fn client() -> Result<&'static reqwest::Client, String> {
    static C: OnceLock<reqwest::Client> = OnceLock::new();
    if let Some(c) = C.get() {
        return Ok(c);
    }
    super::install_tls();
    let c = reqwest::Client::builder()
        .user_agent(concat!("MeeBI/", env!("CARGO_PKG_VERSION")))
        .connect_timeout(Duration::from_secs(20))
        .timeout(Duration::from_secs(300))
        .build()
        .map_err(|e| e.to_string())?;
    Ok(C.get_or_init(|| c))
}

pub fn check_url(url: &str) -> Result<reqwest::Url, String> {
    let u = reqwest::Url::parse(url.trim()).map_err(|_| format!("{url} is not a web address."))?;
    match u.scheme() {
        "http" | "https" => Ok(u),
        s => Err(format!("MeeBI only reads http and https links, not {s}.")),
    }
}

pub async fn fetch(url: &str, method: &str, headers: HashMap<String, String>, body: Option<String>) -> Result<HttpResponse, String> {
    let u = check_url(url)?;
    let m = reqwest::Method::from_bytes(method.trim().to_ascii_uppercase().as_bytes()).map_err(|_| format!("{method} is not an HTTP method."))?;
    let mut req = client()?.request(m.clone(), u);
    for (k, v) in &headers {
        req = req.header(k.as_str(), v.as_str());
    }
    if let Some(b) = body.filter(|_| m != reqwest::Method::GET && m != reqwest::Method::HEAD) {
        req = req.body(b);
    }
    let res = req.send().await.map_err(|e| {
        if e.is_timeout() { "The site took too long to answer.".to_string() } else if e.is_connect() { format!("Couldn't reach the site: {e}") } else { e.to_string() }
    })?;
    let status = res.status();
    if res.content_length().is_some_and(|n| n as usize > MAX_BYTES) {
        return Err("The response is larger than 512 MB. Download it as a file and open it with Big file instead.".into());
    }
    let mut out = HashMap::new();
    for (k, v) in res.headers() {
        let v = String::from_utf8_lossy(v.as_bytes()).into_owned();
        out.entry(k.as_str().to_ascii_lowercase()).and_modify(|x: &mut String| { x.push_str(", "); x.push_str(&v); }).or_insert(v);
    }
    let text = res.text().await.map_err(|e| format!("The answer was cut off: {e}"))?;
    Ok(HttpResponse { status: status.as_u16(), status_text: status.canonical_reason().unwrap_or("").to_string(), headers: out, text })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_web_links() {
        assert!(check_url("https://api.example.com/v1?x=1").is_ok());
        assert!(check_url(" http://localhost:8080/odata ").is_ok());
        assert!(check_url("file:///C:/Windows/win.ini").is_err());
        assert!(check_url("not a url").is_err());
    }
}
