// Offline Q&A: a small language model that runs inside MeeBI itself (llama.cpp compiled into
// MeeBI.exe), so the desktop app can read requests without the internet. It is given exactly what
// the website's planner is given, the request and the column headings with their types, and it
// answers with the same JSON plan. MeeBI's own engine still works out every number.
//
// The model file lives in MeeBI's own folder (%LOCALAPPDATA%\com.meeket.meebi\ai). The installer
// asks once whether to set it up now (the first time MeeBI opens) or later (quietly in the
// background). Either way it is downloaded once, checked against its SHA-256, and kept.

use std::io::{Read, Write};
use std::num::NonZeroU32;
use std::path::{Path, PathBuf};
use std::sync::{Mutex, OnceLock};
use std::time::Duration;

use serde::Serialize;
use sha2::{Digest, Sha256};
use tauri::{AppHandle, Emitter, Manager};

/// The model: Qwen3 4B (Apache 2.0, free for commercial use), 4-bit, about 2.5 GB. Runs on an
/// ordinary laptop with 8 GB of memory, on the CPU.
pub const MODEL_FILE: &str = "Qwen3-4B-Q4_K_M.gguf";
pub const MODEL_URL: &str = "https://huggingface.co/Qwen/Qwen3-4B-GGUF/resolve/main/Qwen3-4B-Q4_K_M.gguf";
pub const MODEL_SHA256: &str = "7485fe6f11af29433bc51cab58009521f205840f5b4ae3a32fa7f92e8534fdf5";

/// What the installer recorded: "now" (set it up the first time MeeBI opens) or "later" (in the background).
pub const CHOICE_FILE: &str = "ai-setup";

#[derive(Clone, Serialize, Default, Debug, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct AiStatus {
    /// absent, downloading, verifying, ready or failed
    pub state: String,
    pub done: u64,
    pub total: u64,
    pub error: Option<String>,
    /// what the installer recorded: now, later, or empty
    pub choice: String,
}

#[derive(Default)]
pub struct AiState {
    status: Mutex<AiStatus>,
    busy: Mutex<bool>,
}

fn model_dir(app: &AppHandle) -> Result<PathBuf, String> {
    let dir = app.path().app_local_data_dir().map_err(|e| e.to_string())?.join("ai");
    std::fs::create_dir_all(&dir).map_err(|e| e.to_string())?;
    Ok(dir)
}

pub fn model_path(app: &AppHandle) -> Result<PathBuf, String> {
    Ok(model_dir(app)?.join(MODEL_FILE))
}

/// The installer's choice, read from the file it wrote next to MeeBI.exe.
pub fn read_choice(dir: &Path) -> String {
    std::fs::read_to_string(dir.join(CHOICE_FILE))
        .map(|s| parse_choice(&s).to_string())
        .unwrap_or_default()
}

pub fn parse_choice(s: &str) -> &'static str {
    match s.trim().to_ascii_lowercase().as_str() {
        "now" => "now",
        "later" => "later",
        _ => "",
    }
}

fn choice(_app: &AppHandle) -> String {
    std::env::current_exe().ok().and_then(|p| p.parent().map(read_choice)).unwrap_or_default()
}

fn set_status(app: &AppHandle, f: impl FnOnce(&mut AiStatus)) {
    let state = app.state::<AiState>();
    let mut s = state.status.lock().unwrap();
    f(&mut s);
    let _ = app.emit("meebi:ai-progress", s.clone());
}

/// Hash a file with SHA-256 (lowercase hex).
pub fn sha256_file(path: &Path) -> Result<String, String> {
    let mut f = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut h = Sha256::new();
    let mut buf = vec![0u8; 1 << 20];
    loop {
        let n = f.read(&mut buf).map_err(|e| e.to_string())?;
        if n == 0 {
            break;
        }
        h.update(&buf[..n]);
    }
    Ok(h.finalize().iter().map(|b| format!("{b:02x}")).collect())
}

/// Download the model into MeeBI's folder, carrying on from a part already downloaded.
async fn download(app: &AppHandle) -> Result<(), String> {
    let path = model_path(app)?;
    if path.is_file() {
        return Ok(());
    }
    let part = path.with_extension("part");
    crate::data::install_tls();
    let client = reqwest::Client::builder()
        .user_agent(concat!("MeeBI/", env!("CARGO_PKG_VERSION")))
        .connect_timeout(Duration::from_secs(30))
        .build()
        .map_err(|e| e.to_string())?;
    let have = std::fs::metadata(&part).map(|m| m.len()).unwrap_or(0);
    let mut req = client.get(MODEL_URL);
    if have > 0 {
        req = req.header("Range", format!("bytes={have}-"));
    }
    let mut res = req.send().await.map_err(|e| e.to_string())?;
    if !res.status().is_success() {
        return Err(format!("the download answered {}", res.status()));
    }
    // a server that ignores Range sends the whole file again
    let resumed = res.status().as_u16() == 206;
    let start = if resumed { have } else { 0 };
    let total = start + res.content_length().unwrap_or(0);
    let mut file = std::fs::OpenOptions::new()
        .create(true)
        .write(true)
        .append(resumed)
        .truncate(!resumed)
        .open(&part)
        .map_err(|e| e.to_string())?;
    let mut done = start;
    let mut last = 0u64;
    set_status(app, |s| { s.state = "downloading".into(); s.done = done; s.total = total; s.error = None; });
    while let Some(chunk) = res.chunk().await.map_err(|e| e.to_string())? {
        file.write_all(&chunk).map_err(|e| e.to_string())?;
        done += chunk.len() as u64;
        if done - last > 8 << 20 {
            last = done;
            set_status(app, |s| { s.done = done; s.total = total; });
        }
    }
    file.flush().map_err(|e| e.to_string())?;
    drop(file);
    set_status(app, |s| { s.state = "verifying".into(); s.done = done; });
    let p = part.clone();
    let hash = tauri::async_runtime::spawn_blocking(move || sha256_file(&p)).await.map_err(|e| e.to_string())??;
    if hash != MODEL_SHA256 {
        let _ = std::fs::remove_file(&part);
        return Err("the downloaded file did not match its checksum, so it was removed".into());
    }
    std::fs::rename(&part, &path).map_err(|e| e.to_string())?;
    Ok(())
}

/// Start setting up (once at a time). Retries a few times with longer waits when the network fails.
pub fn start_install(app: AppHandle) {
    {
        let state = app.state::<AiState>();
        let mut busy = state.busy.lock().unwrap();
        if *busy {
            return;
        }
        *busy = true;
    }
    tauri::async_runtime::spawn(async move {
        let mut wait = 30u64;
        let mut result = Err(String::new());
        for _ in 0..6 {
            result = download(&app).await;
            if result.is_ok() {
                break;
            }
            set_status(&app, |s| { s.state = "failed".into(); s.error = result.clone().err(); });
            tokio::time::sleep(Duration::from_secs(wait)).await;
            wait = (wait * 3).min(1800);
        }
        match result {
            Ok(()) => set_status(&app, |s| { s.state = "ready".into(); s.done = s.total.max(s.done); s.error = None; }),
            Err(e) => set_status(&app, |s| { s.state = "failed".into(); s.error = Some(e); }),
        }
        *app.state::<AiState>().busy.lock().unwrap() = false;
    });
}

/// At start: what is there; "later" (or no choice) begins the quiet download after a minute.
pub fn on_start(app: &AppHandle) {
    let ready = model_path(app).map(|p| p.is_file()).unwrap_or(false);
    let ch = choice(app);
    {
        let state = app.state::<AiState>();
        let mut s = state.status.lock().unwrap();
        s.state = if ready { "ready".into() } else { "absent".into() };
        s.choice = ch.clone();
    }
    if !ready && ch != "now" {
        let h = app.clone();
        tauri::async_runtime::spawn(async move {
            tokio::time::sleep(Duration::from_secs(60)).await;
            start_install(h);
        });
    }
}

#[tauri::command]
pub fn ai_status(app: AppHandle) -> AiStatus {
    let state = app.state::<AiState>();
    let mut s = state.status.lock().unwrap().clone();
    if s.state.is_empty() || s.state == "absent" {
        if model_path(&app).map(|p| p.is_file()).unwrap_or(false) {
            s.state = "ready".into();
        } else if s.state.is_empty() {
            s.state = "absent".into();
        }
    }
    s
}

#[tauri::command]
pub fn ai_install(app: AppHandle) -> AiStatus {
    start_install(app.clone());
    ai_status(app)
}

// ── running the model ───────────────────────────────────────────────────────

/// JSON only: the model can't write anything but a JSON object.
const JSON_GRAMMAR: &str = r#"
root   ::= object
value  ::= object | array | string | number | ("true" | "false" | "null") ws
object ::= "{" ws ( string ":" ws value ("," ws string ":" ws value)* )? "}" ws
array  ::= "[" ws ( value ("," ws value)* )? "]" ws
string ::= "\"" ( [^"\\\x7F\x00-\x1F] | "\\" (["\\bfnrt/] | "u" [0-9a-fA-F]{4}) )* "\"" ws
number ::= "-"? [0-9]+ ("." [0-9]+)? ([eE] [-+]? [0-9]+)? ws
ws     ::= | " " | "\n" [ \t]{0,20}
"#;

struct Engine {
    backend: llama_cpp_2::llama_backend::LlamaBackend,
    model: llama_cpp_2::model::LlamaModel,
    /// MeeBI's own tuning, when a trained adapter has been placed next to the model
    tuned: Option<llama_cpp_2::model::LlamaLoraAdapter>,
}

/// A LoRA adapter trained on MeeBI's learned plans (see scripts/export-training-data.mjs). Optional.
pub const ADAPTER_FILE: &str = "meebi-planner-lora.gguf";

/// Who the model is and how it answers. The rest of the rules are in the prompt the app sends.
const PERSONA: &str = "You are MeeBI AI, the planner inside the MeeBI spreadsheet and BI app. You read a person's request and the column headings of their data, and you answer with exactly one JSON object: the plan MeeBI's engine will carry out. You are careful and literal: you use only column names from the outline, spelled exactly, you make one step for each thing asked, in the order asked, and you never invent a number, a name or a value (numbers come only from blanks MeeBI fills). When the request cannot be read safely you ask one short question instead. Your words are short, plain and friendly.";

static ENGINE: OnceLock<Mutex<Option<Engine>>> = OnceLock::new();

fn generate(engine: &mut Engine, prompt: &str, max_tokens: usize) -> Result<String, String> {
    use llama_cpp_2::context::params::LlamaContextParams;
    use llama_cpp_2::llama_batch::LlamaBatch;
    use llama_cpp_2::model::LlamaChatMessage;
    use llama_cpp_2::sampling::LlamaSampler;

    let model = &engine.model;
    let chat = [
        LlamaChatMessage::new("system".into(), PERSONA.into()).map_err(|e| e.to_string())?,
        LlamaChatMessage::new("user".into(), format!("{prompt}\n/no_think")).map_err(|e| e.to_string())?,
    ];
    let text = match model.chat_template(None) {
        Ok(t) => model.apply_chat_template(&t, &chat, true).map_err(|e| e.to_string())?,
        Err(_) => format!("<|im_start|>system\n{}<|im_end|>\n<|im_start|>user\n{prompt}\n/no_think<|im_end|>\n<|im_start|>assistant\n<think>\n\n</think>\n\n", PERSONA),
    };
    let vocab = model.vocab();
    let tokens = vocab.tokenize(text.as_bytes(), false, true);
    let n_ctx = (tokens.len() + max_tokens + 16).max(2048) as u32;
    let threads = std::thread::available_parallelism().map(|n| n.get()).unwrap_or(4).clamp(1, 8) as i32;
    let params = LlamaContextParams::default()
        .with_n_ctx(NonZeroU32::new(n_ctx))
        .with_n_batch(512)
        .with_n_threads(threads)
        .with_n_threads_batch(threads);
    let mut ctx = model.new_context(&engine.backend, params).map_err(|e| e.to_string())?;
    if let Some(tuned) = engine.tuned.as_mut() {
        // a damaged adapter is skipped: the base model still plans
        let _ = ctx.lora_adapter_set(tuned, 1.0);
    }
    // the prompt, in batches
    let mut batch = LlamaBatch::new(512, 1);
    let last = tokens.len() as i32 - 1;
    for (chunk_i, chunk) in tokens.chunks(512).enumerate() {
        batch.clear();
        for (j, t) in chunk.iter().enumerate() {
            let pos = (chunk_i * 512 + j) as i32;
            batch.add(*t, pos, &[0], pos == last).map_err(|e| e.to_string())?;
        }
        ctx.decode(&mut batch).map_err(|e| e.to_string())?;
    }
    let mut sampler = LlamaSampler::chain_simple([
        LlamaSampler::grammar(model, JSON_GRAMMAR, "root").map_err(|e| e.to_string())?,
        LlamaSampler::greedy(),
    ]);
    let mut out: Vec<u8> = Vec::new();
    let mut pos = tokens.len() as i32;
    let mut depth = 0i32;
    let mut started = false;
    for _ in 0..max_tokens {
        let tok = sampler.sample(&ctx, batch.n_tokens() - 1);
        sampler.accept(tok);
        if vocab.is_eog(tok) {
            break;
        }
        let piece = vocab.token_to_piece(tok, false, None);
        for b in &piece {
            match b {
                b'{' => { depth += 1; started = true; }
                b'}' => depth -= 1,
                _ => {}
            }
        }
        out.extend_from_slice(&piece);
        // the object is closed: done
        if started && depth <= 0 {
            break;
        }
        batch.clear();
        batch.add(tok, pos, &[0], true).map_err(|e| e.to_string())?;
        pos += 1;
        ctx.decode(&mut batch).map_err(|e| e.to_string())?;
    }
    Ok(String::from_utf8_lossy(&out).into_owned())
}

/// Read a request with the offline model: the same prompt the website's planner gets, JSON back.
#[tauri::command]
pub async fn ai_plan(app: AppHandle, prompt: String) -> Result<String, String> {
    let path = model_path(&app)?;
    if !path.is_file() {
        return Err("offline Q&A is not set up yet".into());
    }
    if prompt.len() > 60_000 {
        return Err("the request is too long".into());
    }
    tauri::async_runtime::spawn_blocking(move || {
        let cell = ENGINE.get_or_init(|| Mutex::new(None));
        let mut guard = cell.lock().map_err(|_| "the offline model is busy".to_string())?;
        if guard.is_none() {
            let mut backend = llama_cpp_2::llama_backend::LlamaBackend::init().map_err(|e| e.to_string())?;
            backend.void_logs();
            let params = llama_cpp_2::model::params::LlamaModelParams::default();
            let mut model = llama_cpp_2::model::LlamaModel::load_from_file(&backend, &path, &params).map_err(|e| e.to_string())?;
            let adapter = path.with_file_name(ADAPTER_FILE);
            let tuned = if adapter.is_file() { model.lora_adapter_init(&adapter).ok() } else { None };
            *guard = Some(Engine { backend, model, tuned });
        }
        generate(guard.as_mut().unwrap(), &prompt, 1200)
    })
    .await
    .map_err(|e| e.to_string())?
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_the_installer_choice() {
        assert_eq!(parse_choice("now\r\n"), "now");
        assert_eq!(parse_choice(" LATER "), "later");
        assert_eq!(parse_choice("whatever"), "");
        let dir = std::env::temp_dir().join(format!("meebi-ai-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        assert_eq!(read_choice(&dir), "");
        std::fs::write(dir.join(CHOICE_FILE), "now").unwrap();
        assert_eq!(read_choice(&dir), "now");
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn hashes_files_the_way_the_download_is_checked() {
        let p = std::env::temp_dir().join(format!("meebi-hash-{}", std::process::id()));
        std::fs::write(&p, b"abc").unwrap();
        assert_eq!(sha256_file(&p).unwrap(), "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
        let _ = std::fs::remove_file(&p);
        assert_eq!(MODEL_SHA256.len(), 64);
    }
}
