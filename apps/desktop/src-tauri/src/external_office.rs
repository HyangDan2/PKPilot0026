//! Standalone Desktop Native External Office Bridge & macOS 4-Tier Fallback.
//!
//! Zero external runtime dependencies (no Python, Node, or bundled LibreOffice).
//! Uses `std::fs`, `std::process::Command`, a lightweight 500ms `std::thread` polling
//! watcher, and a built-in RFC 4648 base64 codec so the release binary stays minimal.

use std::collections::HashMap;
use std::fs::{self, OpenOptions};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};
use std::thread::{self, JoinHandle};
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};

use serde::{Deserialize, Serialize};
use tauri::{AppHandle, Emitter, Manager, State};

pub const EVENT_FILE_CHANGED: &str = "external-office:file-changed";
pub const EVENT_LOCK_CHANGED: &str = "external-office:lock-changed";

const POLL_INTERVAL_MS: u64 = 500;
const SLEEP_SLICE_MS: u64 = 50;
const DEBOUNCE_DURATION: Duration = Duration::from_millis(400);

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct DetectedOfficeApp {
    pub id: String,
    pub name: String,
    pub kind: String,
    pub is_default: bool,
    pub requires_applescript_export: bool,
    pub is_preview_only: bool,
    pub executable_path: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct ExternalOfficeDetectResult {
    pub os: String,
    pub apps: Vec<DetectedOfficeApp>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct ExternalOfficeOpenResult {
    pub watched_path: String,
    pub app_used: String,
    pub requires_applescript_export: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct ExternalOfficeLockStatus {
    pub locked: bool,
    pub lock_file: Option<String>,
    pub reason: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct ExternalOfficeSafeSaveResult {
    pub status: String,
    pub path: String,
    pub staged_path: Option<String>,
    pub reason: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct ExternalOfficeExportResult {
    pub bytes_base64: String,
    pub exported_path: String,
    pub app_name: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
struct FileChangedPayload {
    path: String,
    bytes_base64: String,
    size_bytes: u64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
struct LockChangedPayload {
    path: String,
    locked: bool,
    lock_file: Option<String>,
    reason: Option<String>,
}

#[derive(Debug, Clone)]
struct WatchedEntry {
    last_mtime: Option<SystemTime>,
    last_len: u64,
    last_locked: bool,
    pending_since: Option<Instant>,
    pending_mtime: Option<SystemTime>,
    pending_len: u64,
}

#[derive(Default)]
struct WatcherInner {
    watched: HashMap<PathBuf, WatchedEntry>,
    worker: Option<JoinHandle<()>>,
}

pub struct ExternalOfficeState {
    inner: Arc<Mutex<WatcherInner>>,
    stop: Arc<AtomicBool>,
}

impl Default for ExternalOfficeState {
    fn default() -> Self {
        Self {
            inner: Arc::new(Mutex::new(WatcherInner::default())),
            stop: Arc::new(AtomicBool::new(false)),
        }
    }
}

impl ExternalOfficeState {
    /// Records or updates a watched path and starts the background polling thread if needed.
    fn watch_path(&self, app_handle: AppHandle, path: PathBuf) {
        let (mtime, len) = file_sig(&path);
        let lock_status = check_lock_status_path(&path);

        let Ok(mut guard) = self.inner.lock() else {
            return;
        };
        guard.watched.insert(
            path,
            WatchedEntry {
                last_mtime: mtime,
                last_len: len,
                last_locked: lock_status.locked,
                pending_since: None,
                pending_mtime: None,
                pending_len: 0,
            },
        );

        if guard.worker.is_none() {
            self.stop.store(false, Ordering::SeqCst);
            let inner = Arc::clone(&self.inner);
            let stop = Arc::clone(&self.stop);
            guard.worker = Some(thread::spawn(move || {
                watcher_loop(app_handle, inner, stop);
            }));
        }
    }

    /// Updates last-known mtime/len after an internal save so the watcher does not echo it back.
    pub(crate) fn acknowledge_internal_write(&self, path: &Path) {
        let (mtime, len) = file_sig(path);
        if let Ok(mut guard) = self.inner.lock() {
            if let Some(entry) = guard.watched.get_mut(path) {
                entry.last_mtime = mtime;
                entry.last_len = len;
                entry.pending_since = None;
                entry.pending_mtime = None;
                entry.pending_len = 0;
            }
        }
    }

    /// Stops the background polling thread and clears watched entries.
    pub(crate) fn stop_watcher(&self) {
        self.stop.store(true, Ordering::SeqCst);
        let handle = {
            let Ok(mut guard) = self.inner.lock() else {
                return;
            };
            guard.watched.clear();
            guard.worker.take()
        };
        if let Some(join_handle) = handle {
            let _ = join_handle.join();
        }
    }
}

/// App shutdown hook called from `main.rs`.
pub fn shutdown(app: &AppHandle) {
    if let Some(state) = app.try_state::<Arc<ExternalOfficeState>>() {
        state.stop_watcher();
    }
}

fn file_sig(path: &Path) -> (Option<SystemTime>, u64) {
    match fs::metadata(path) {
        Ok(meta) => (meta.modified().ok(), meta.len()),
        Err(_) => (None, 0),
    }
}

fn watcher_loop(
    app_handle: AppHandle,
    inner: Arc<Mutex<WatcherInner>>,
    stop: Arc<AtomicBool>,
) {
    let slices = (POLL_INTERVAL_MS / SLEEP_SLICE_MS).max(1);
    while !stop.load(Ordering::Relaxed) {
        for _ in 0..slices {
            if stop.load(Ordering::Relaxed) {
                return;
            }
            thread::sleep(Duration::from_millis(SLEEP_SLICE_MS));
        }

        let mut file_events: Vec<FileChangedPayload> = Vec::new();
        let mut lock_events: Vec<LockChangedPayload> = Vec::new();

        if let Ok(mut guard) = inner.lock() {
            let now = Instant::now();
            for (path, entry) in guard.watched.iter_mut() {
                let lock_status = check_lock_status_path(path);
                if lock_status.locked != entry.last_locked {
                    entry.last_locked = lock_status.locked;
                    lock_events.push(LockChangedPayload {
                        path: path.to_string_lossy().into_owned(),
                        locked: lock_status.locked,
                        lock_file: lock_status.lock_file.clone(),
                        reason: lock_status.reason.clone(),
                    });
                }

                let (mtime, len) = file_sig(path);
                let changed_from_last = mtime != entry.last_mtime || len != entry.last_len;

                if !changed_from_last {
                    entry.pending_since = None;
                    entry.pending_mtime = None;
                    entry.pending_len = 0;
                    continue;
                }

                // Track stability across polls (400ms debounce) so we don't read mid-write.
                if entry.pending_mtime != mtime || entry.pending_len != len {
                    entry.pending_since = Some(now);
                    entry.pending_mtime = mtime;
                    entry.pending_len = len;
                    continue;
                }

                let settled = entry
                    .pending_since
                    .map(|since| now.duration_since(since) >= DEBOUNCE_DURATION)
                    .unwrap_or(false);

                if !settled || len == 0 {
                    continue;
                }

                // Avoid emitting while a temporary write lock is actively blocking reads.
                if let Ok(bytes) = fs::read(path) {
                    if bytes.len() as u64 == len {
                        entry.last_mtime = mtime;
                        entry.last_len = len;
                        entry.pending_since = None;
                        entry.pending_mtime = None;
                        entry.pending_len = 0;
                        file_events.push(FileChangedPayload {
                            path: path.to_string_lossy().into_owned(),
                            bytes_base64: base64_encode(&bytes),
                            size_bytes: len,
                        });
                    }
                }
            }
        }

        for payload in lock_events {
            let _ = app_handle.emit(EVENT_LOCK_CHANGED, payload);
        }
        for payload in file_events {
            let _ = app_handle.emit(EVENT_FILE_CHANGED, payload);
        }
    }
}

// ---------------------------------------------------------------------------
// Zero-dependency RFC 4648 Base64 codec
// ---------------------------------------------------------------------------

const B64_TABLE: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

pub(crate) fn base64_encode(input: &[u8]) -> String {
    let mut out = String::with_capacity(((input.len() + 2) / 3) * 4);
    let mut chunks = input.chunks_exact(3);
    for chunk in chunks.by_ref() {
        let n = ((chunk[0] as u32) << 16) | ((chunk[1] as u32) << 8) | (chunk[2] as u32);
        out.push(B64_TABLE[((n >> 18) & 0x3f) as usize] as char);
        out.push(B64_TABLE[((n >> 12) & 0x3f) as usize] as char);
        out.push(B64_TABLE[((n >> 6) & 0x3f) as usize] as char);
        out.push(B64_TABLE[(n & 0x3f) as usize] as char);
    }
    let rem = chunks.remainder();
    if rem.len() == 1 {
        let n = (rem[0] as u32) << 16;
        out.push(B64_TABLE[((n >> 18) & 0x3f) as usize] as char);
        out.push(B64_TABLE[((n >> 12) & 0x3f) as usize] as char);
        out.push('=');
        out.push('=');
    } else if rem.len() == 2 {
        let n = ((rem[0] as u32) << 16) | ((rem[1] as u32) << 8);
        out.push(B64_TABLE[((n >> 18) & 0x3f) as usize] as char);
        out.push(B64_TABLE[((n >> 12) & 0x3f) as usize] as char);
        out.push(B64_TABLE[((n >> 6) & 0x3f) as usize] as char);
        out.push('=');
    }
    out
}

fn b64_val(byte: u8) -> Option<u8> {
    match byte {
        b'A'..=b'Z' => Some(byte - b'A'),
        b'a'..=b'z' => Some(byte - b'a' + 26),
        b'0'..=b'9' => Some(byte - b'0' + 52),
        b'+' => Some(62),
        b'/' => Some(63),
        _ => None,
    }
}

pub(crate) fn base64_decode(input: &str) -> Result<Vec<u8>, String> {
    let cleaned: Vec<u8> = input
        .bytes()
        .filter(|b| !matches!(b, b' ' | b'\n' | b'\r' | b'\t'))
        .collect();
    if cleaned.is_empty() {
        return Ok(Vec::new());
    }
    if cleaned.len() % 4 != 0 {
        return Err("invalid base64 length".to_string());
    }

    let mut out = Vec::with_capacity((cleaned.len() / 4) * 3);
    for (idx, chunk) in cleaned.chunks_exact(4).enumerate() {
        let is_last = (idx + 1) * 4 == cleaned.len();
        let c0 = b64_val(chunk[0]).ok_or_else(|| "invalid base64 character".to_string())?;
        let c1 = b64_val(chunk[1]).ok_or_else(|| "invalid base64 character".to_string())?;

        if chunk[2] == b'=' {
            if !is_last || chunk[3] != b'=' {
                return Err("invalid base64 padding".to_string());
            }
            let n = ((c0 as u32) << 18) | ((c1 as u32) << 12);
            out.push(((n >> 16) & 0xff) as u8);
        } else if chunk[3] == b'=' {
            if !is_last {
                return Err("invalid base64 padding".to_string());
            }
            let c2 = b64_val(chunk[2]).ok_or_else(|| "invalid base64 character".to_string())?;
            let n = ((c0 as u32) << 18) | ((c1 as u32) << 12) | ((c2 as u32) << 6);
            out.push(((n >> 16) & 0xff) as u8);
            out.push(((n >> 8) & 0xff) as u8);
        } else {
            let c2 = b64_val(chunk[2]).ok_or_else(|| "invalid base64 character".to_string())?;
            let c3 = b64_val(chunk[3]).ok_or_else(|| "invalid base64 character".to_string())?;
            let n = ((c0 as u32) << 18)
                | ((c1 as u32) << 12)
                | ((c2 as u32) << 6)
                | (c3 as u32);
            out.push(((n >> 16) & 0xff) as u8);
            out.push(((n >> 8) & 0xff) as u8);
            out.push((n & 0xff) as u8);
        }
    }
    Ok(out)
}

// ---------------------------------------------------------------------------
// OS Detection (macOS 4-Tier, Windows, Linux)
// ---------------------------------------------------------------------------

fn normalize_kind(kind: &str) -> String {
    match kind.trim().to_ascii_lowercase().as_str() {
        "pptx" | "ppt" | "presentation" => "pptx".to_string(),
        "xlsx" | "xls" | "spreadsheet" => "xlsx".to_string(),
        "docx" | "doc" | "document" => "docx".to_string(),
        other => other.to_string(),
    }
}

pub(crate) fn detect_office_apps(kind: &str) -> ExternalOfficeDetectResult {
    let norm_kind = normalize_kind(kind);

    #[cfg(target_os = "macos")]
    {
        let mut apps = Vec::new();

        // Tier 1: Microsoft Office for Mac & LibreOffice (native OOXML)
        let ms_app = match norm_kind.as_str() {
            "pptx" => Some((
                "ms-powerpoint",
                "Microsoft PowerPoint",
                "/Applications/Microsoft PowerPoint.app",
            )),
            "xlsx" => Some((
                "ms-excel",
                "Microsoft Excel",
                "/Applications/Microsoft Excel.app",
            )),
            "docx" => Some((
                "ms-word",
                "Microsoft Word",
                "/Applications/Microsoft Word.app",
            )),
            _ => None,
        };
        if let Some((id, name, path)) = ms_app {
            if Path::new(path).exists() {
                apps.push(DetectedOfficeApp {
                    id: id.to_string(),
                    name: name.to_string(),
                    kind: norm_kind.clone(),
                    is_default: false,
                    requires_applescript_export: false,
                    is_preview_only: false,
                    executable_path: path.to_string(),
                });
            }
        }

        let libreoffice_path = "/Applications/LibreOffice.app";
        if Path::new(libreoffice_path).exists() {
            apps.push(DetectedOfficeApp {
                id: "libreoffice".to_string(),
                name: "LibreOffice".to_string(),
                kind: norm_kind.clone(),
                is_default: false,
                requires_applescript_export: false,
                is_preview_only: false,
                executable_path: libreoffice_path.to_string(),
            });
        }

        // Tier 2: Apple iWork (requires AppleScript export back to OOXML)
        let iwork_app = match norm_kind.as_str() {
            "pptx" => Some(("apple-keynote", "Keynote", "/Applications/Keynote.app")),
            "xlsx" => Some(("apple-numbers", "Numbers", "/Applications/Numbers.app")),
            "docx" => Some(("apple-pages", "Pages", "/Applications/Pages.app")),
            _ => None,
        };
        if let Some((id, name, path)) = iwork_app {
            if Path::new(path).exists() {
                apps.push(DetectedOfficeApp {
                    id: id.to_string(),
                    name: name.to_string(),
                    kind: norm_kind.clone(),
                    is_default: false,
                    requires_applescript_export: true,
                    is_preview_only: false,
                    executable_path: path.to_string(),
                });
            }
        }

        // Tier 3: OS built-in Quick Look (0-MB native preview)
        let qlmanage_path = "/usr/bin/qlmanage";
        if Path::new(qlmanage_path).exists() {
            apps.push(DetectedOfficeApp {
                id: "macos-quicklook".to_string(),
                name: "Quick Look".to_string(),
                kind: norm_kind.clone(),
                is_default: false,
                requires_applescript_export: false,
                is_preview_only: true,
                executable_path: qlmanage_path.to_string(),
            });
        }

        if let Some(first) = apps.first_mut() {
            first.is_default = true;
        }

        return ExternalOfficeDetectResult {
            os: "macos".to_string(),
            apps,
        };
    }

    #[cfg(target_os = "windows")]
    {
        let mut apps = Vec::new();

        let ms_exe = match norm_kind.as_str() {
            "pptx" => Some(("ms-powerpoint", "Microsoft PowerPoint", "POWERPNT.EXE")),
            "xlsx" => Some(("ms-excel", "Microsoft Excel", "EXCEL.EXE")),
            "docx" => Some(("ms-word", "Microsoft Word", "WINWORD.EXE")),
            _ => None,
        };
        if let Some((id, name, exe)) = ms_exe {
            let candidates = [
                format!(r"C:\Program Files\Microsoft Office\root\Office16\{exe}"),
                format!(r"C:\Program Files (x86)\Microsoft Office\root\Office16\{exe}"),
                format!(r"C:\Program Files\Microsoft Office\Office16\{exe}"),
                format!(r"C:\Program Files (x86)\Microsoft Office\Office16\{exe}"),
            ];
            if let Some(found) = candidates.iter().find(|p| Path::new(p).exists()) {
                apps.push(DetectedOfficeApp {
                    id: id.to_string(),
                    name: name.to_string(),
                    kind: norm_kind.clone(),
                    is_default: false,
                    requires_applescript_export: false,
                    is_preview_only: false,
                    executable_path: found.clone(),
                });
            }
        }

        let hnc_exe = match norm_kind.as_str() {
            "pptx" => Some(("hancom-show", "Hancom Office Hanshow", "HShow.exe")),
            "xlsx" => Some(("hancom-cell", "Hancom Office Hancell", "HCell.exe")),
            "docx" => Some(("hancom-word", "Hancom Office Hword", "Hwp.exe")),
            _ => None,
        };
        if let Some((id, name, exe)) = hnc_exe {
            let candidates = [
                format!(r"C:\Program Files (x86)\Hnc\Office 2022\HOffice120\Bin\{exe}"),
                format!(r"C:\Program Files (x86)\Hnc\Office 2020\HOffice110\Bin\{exe}"),
                format!(r"C:\Program Files (x86)\Hnc\Office NEO\HOffice96\Bin\{exe}"),
                format!(r"C:\Program Files\Hnc\Office 2022\HOffice120\Bin\{exe}"),
            ];
            if let Some(found) = candidates.iter().find(|p| Path::new(p).exists()) {
                apps.push(DetectedOfficeApp {
                    id: id.to_string(),
                    name: name.to_string(),
                    kind: norm_kind.clone(),
                    is_default: false,
                    requires_applescript_export: false,
                    is_preview_only: false,
                    executable_path: found.clone(),
                });
            }
        }

        let lo_candidates = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ];
        if let Some(found) = lo_candidates.iter().find(|p| Path::new(p).exists()) {
            apps.push(DetectedOfficeApp {
                id: "libreoffice".to_string(),
                name: "LibreOffice".to_string(),
                kind: norm_kind.clone(),
                is_default: false,
                requires_applescript_export: false,
                is_preview_only: false,
                executable_path: (*found).to_string(),
            });
        }

        apps.push(DetectedOfficeApp {
            id: "windows-default".to_string(),
            name: "OS Default Application".to_string(),
            kind: norm_kind.clone(),
            is_default: false,
            requires_applescript_export: false,
            is_preview_only: false,
            executable_path: "cmd".to_string(),
        });

        if let Some(first) = apps.first_mut() {
            first.is_default = true;
        }

        return ExternalOfficeDetectResult {
            os: "windows".to_string(),
            apps,
        };
    }

    #[cfg(target_os = "linux")]
    {
        let mut apps = Vec::new();

        if let Some(path) = find_in_path(&["libreoffice", "soffice"]) {
            apps.push(DetectedOfficeApp {
                id: "libreoffice".to_string(),
                name: "LibreOffice".to_string(),
                kind: norm_kind.clone(),
                is_default: false,
                requires_applescript_export: false,
                is_preview_only: false,
                executable_path: path,
            });
        }

        if let Some(path) = find_in_path(&["onlyoffice-desktopeditors"]) {
            apps.push(DetectedOfficeApp {
                id: "onlyoffice".to_string(),
                name: "ONLYOFFICE Desktop Editors".to_string(),
                kind: norm_kind.clone(),
                is_default: false,
                requires_applescript_export: false,
                is_preview_only: false,
                executable_path: path,
            });
        }

        if let Some(path) = find_in_path(&["xdg-open"]) {
            apps.push(DetectedOfficeApp {
                id: "xdg-open".to_string(),
                name: "OS Default Application".to_string(),
                kind: norm_kind.clone(),
                is_default: false,
                requires_applescript_export: false,
                is_preview_only: false,
                executable_path: path,
            });
        }

        if let Some(first) = apps.first_mut() {
            first.is_default = true;
        }

        return ExternalOfficeDetectResult {
            os: "linux".to_string(),
            apps,
        };
    }

    #[cfg(not(any(target_os = "macos", target_os = "windows", target_os = "linux")))]
    {
        ExternalOfficeDetectResult {
            os: std::env::consts::OS.to_string(),
            apps: Vec::new(),
        }
    }
}

#[cfg(target_os = "linux")]
fn find_in_path(names: &[&str]) -> Option<String> {
    let path_var = std::env::var_os("PATH")?;
    for name in names {
        for dir in std::env::split_paths(&path_var) {
            let candidate = dir.join(name);
            if candidate.is_file() {
                return Some(candidate.to_string_lossy().into_owned());
            }
        }
    }
    None
}

// ---------------------------------------------------------------------------
// Path Materialization, Lock Detection, and Atomic / Staged Safe Save
// ---------------------------------------------------------------------------

fn sanitize_filename(filename: &str, fallback_ext: &str) -> String {
    let base = Path::new(filename)
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or(filename);
    let cleaned: String = base
        .chars()
        .map(|ch| {
            if ch.is_control() || matches!(ch, '/' | '\\' | ':' | '*' | '?' | '"' | '<' | '>' | '|')
            {
                '_'
            } else {
                ch
            }
        })
        .collect();
    let trimmed = cleaned.trim().trim_matches('.');
    if trimmed.is_empty() {
        let ext = if fallback_ext.is_empty() {
            "bin"
        } else {
            fallback_ext
        };
        format!("document.{ext}")
    } else {
        trimmed.to_string()
    }
}

fn materialize_path(
    app_handle: &AppHandle,
    path: Option<String>,
    bytes_base64: Option<String>,
    filename: &str,
    kind: &str,
) -> Result<PathBuf, String> {
    if let Some(p) = path {
        let trimmed = p.trim();
        if !trimmed.is_empty() {
            return Ok(PathBuf::from(trimmed));
        }
    }

    let b64 = bytes_base64
        .ok_or_else(|| "either path or bytesBase64 must be provided".to_string())?;
    let bytes = base64_decode(&b64)?;

    let cache_dir = app_handle
        .path()
        .app_cache_dir()
        .unwrap_or_else(|_| std::env::temp_dir().join("hd2lab-office"));
    let workspace_dir = cache_dir.join("workspace");
    fs::create_dir_all(&workspace_dir)
        .map_err(|e| format!("failed to create workspace cache directory: {e}"))?;

    let safe_name = sanitize_filename(filename, &normalize_kind(kind));
    let target = workspace_dir.join(safe_name);
    atomic_write(&target, &bytes)?;
    Ok(target)
}

pub(crate) fn check_lock_status_path(path: &Path) -> ExternalOfficeLockStatus {
    if let (Some(parent), Some(file_name)) = (path.parent(), path.file_name().and_then(|s| s.to_str()))
    {
        // 1. Microsoft Office sibling lock file: ~$<filename>
        let ms_lock = parent.join(format!("~${file_name}"));
        if ms_lock.exists() {
            return ExternalOfficeLockStatus {
                locked: true,
                lock_file: Some(ms_lock.to_string_lossy().into_owned()),
                reason: Some("ms_office_lock_file".to_string()),
            };
        }

        // 2. LibreOffice sibling lock file: .~lock.<filename>#
        let lo_lock = parent.join(format!(".~lock.{file_name}#"));
        if lo_lock.exists() {
            return ExternalOfficeLockStatus {
                locked: true,
                lock_file: Some(lo_lock.to_string_lossy().into_owned()),
                reason: Some("libreoffice_lock_file".to_string()),
            };
        }
    }

    // 3. Non-destructive write-open check (catches Windows exclusive locks & POSIX write restrictions)
    if path.exists() {
        match OpenOptions::new().read(true).write(true).open(path) {
            Ok(_) => {}
            Err(err) => {
                return ExternalOfficeLockStatus {
                    locked: true,
                    lock_file: None,
                    reason: Some(format!("os_write_lock: {err}")),
                };
            }
        }
    }

    ExternalOfficeLockStatus {
        locked: false,
        lock_file: None,
        reason: None,
    }
}

pub(crate) fn next_staging_path(path: &Path) -> PathBuf {
    let parent = path.parent().unwrap_or_else(|| Path::new("."));
    let stem = path
        .file_stem()
        .and_then(|s| s.to_str())
        .filter(|s| !s.is_empty())
        .unwrap_or("document");
    let ext = path.extension().and_then(|s| s.to_str());

    let mut rev: u32 = 2;
    loop {
        let candidate_name = match ext {
            Some(e) if !e.is_empty() => format!("{stem}.rev{rev}.{e}"),
            _ => format!("{stem}.rev{rev}"),
        };
        let candidate = parent.join(candidate_name);
        if !candidate.exists() {
            return candidate;
        }
        rev = rev.saturating_add(1);
    }
}

fn atomic_write(target: &Path, bytes: &[u8]) -> Result<(), String> {
    if let Some(parent) = target.parent() {
        if !parent.as_os_str().is_empty() {
            fs::create_dir_all(parent)
                .map_err(|e| format!("failed to create parent directory: {e}"))?;
        }
    }

    let parent = target.parent().unwrap_or_else(|| Path::new("."));
    let file_name = target
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or("document");
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let tmp_path = parent.join(format!(".{file_name}.tmp.{}.{nanos}", std::process::id()));

    let write_res = (|| -> std::io::Result<()> {
        let mut file = OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&tmp_path)?;
        file.write_all(bytes)?;
        file.sync_all()?;
        Ok(())
    })();

    if let Err(err) = write_res {
        let _ = fs::remove_file(&tmp_path);
        return Err(format!("failed to write temporary file: {err}"));
    }

    if let Err(err) = fs::rename(&tmp_path, target) {
        let _ = fs::remove_file(&tmp_path);
        return Err(format!("failed to atomically rename saved file: {err}"));
    }
    Ok(())
}

pub(crate) fn safe_save_impl(
    path: &Path,
    bytes: &[u8],
    state: Option<&ExternalOfficeState>,
) -> Result<ExternalOfficeSafeSaveResult, String> {
    let lock_status = check_lock_status_path(path);
    let path_str = path.to_string_lossy().into_owned();

    if lock_status.locked {
        let staged = next_staging_path(path);
        atomic_write(&staged, bytes)?;
        return Ok(ExternalOfficeSafeSaveResult {
            status: "staged".to_string(),
            path: path_str,
            staged_path: Some(staged.to_string_lossy().into_owned()),
            reason: Some("locked".to_string()),
        });
    }

    atomic_write(path, bytes)?;
    if let Some(st) = state {
        st.acknowledge_internal_write(path);
    }

    Ok(ExternalOfficeSafeSaveResult {
        status: "saved".to_string(),
        path: path_str,
        staged_path: None,
        reason: None,
    })
}

// ---------------------------------------------------------------------------
// App Launching Helpers
// ---------------------------------------------------------------------------

fn launch_app(path: &Path, chosen: Option<&DetectedOfficeApp>) -> Result<String, String> {
    #[cfg(target_os = "macos")]
    {
        if let Some(app) = chosen {
            if app.is_preview_only && app.executable_path == "/usr/bin/qlmanage" {
                Command::new("/usr/bin/qlmanage")
                    .arg("-p")
                    .arg(path)
                    .stdin(Stdio::null())
                    .stdout(Stdio::null())
                    .stderr(Stdio::null())
                    .spawn()
                    .map_err(|e| format!("failed to launch Quick Look: {e}"))?;
                return Ok(app.name.clone());
            }
            Command::new("open")
                .arg("-a")
                .arg(&app.executable_path)
                .arg(path)
                .stdin(Stdio::null())
                .stdout(Stdio::null())
                .stderr(Stdio::null())
                .spawn()
                .map_err(|e| format!("failed to launch {}: {e}", app.name))?;
            return Ok(app.name.clone());
        }

        Command::new("open")
            .arg(path)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()
            .map_err(|e| format!("failed to open document with macOS default handler: {e}"))?;
        return Ok("macOS Default".to_string());
    }

    #[cfg(target_os = "windows")]
    {
        if let Some(app) = chosen {
            if app.id != "windows-default" && Path::new(&app.executable_path).exists() {
                Command::new(&app.executable_path)
                    .arg(path)
                    .stdin(Stdio::null())
                    .stdout(Stdio::null())
                    .stderr(Stdio::null())
                    .spawn()
                    .map_err(|e| format!("failed to launch {}: {e}", app.name))?;
                return Ok(app.name.clone());
            }
        }
        Command::new("cmd")
            .args(["/C", "start", ""])
            .arg(path)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()
            .map_err(|e| format!("failed to open document with Windows shell: {e}"))?;
        return Ok(chosen
            .map(|a| a.name.clone())
            .unwrap_or_else(|| "Windows Default".to_string()));
    }

    #[cfg(target_os = "linux")]
    {
        if let Some(app) = chosen {
            Command::new(&app.executable_path)
                .arg(path)
                .stdin(Stdio::null())
                .stdout(Stdio::null())
                .stderr(Stdio::null())
                .spawn()
                .map_err(|e| format!("failed to launch {}: {e}", app.name))?;
            return Ok(app.name.clone());
        }
        Command::new("xdg-open")
            .arg(path)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()
            .map_err(|e| format!("failed to open document with xdg-open: {e}"))?;
        return Ok("xdg-open".to_string());
    }

    #[cfg(not(any(target_os = "macos", target_os = "windows", target_os = "linux")))]
    {
        let _ = (path, chosen);
        Err("external office launch is not supported on this OS".to_string())
    }
}

// ---------------------------------------------------------------------------
// Tauri Commands
// ---------------------------------------------------------------------------

#[tauri::command]
pub fn external_office_detect(kind: String) -> Result<ExternalOfficeDetectResult, String> {
    Ok(detect_office_apps(&kind))
}

#[tauri::command]
pub fn external_office_open(
    app_handle: AppHandle,
    state: State<'_, Arc<ExternalOfficeState>>,
    path: Option<String>,
    bytes_base64: Option<String>,
    filename: String,
    kind: String,
    app_id: Option<String>,
) -> Result<ExternalOfficeOpenResult, String> {
    let target_path = materialize_path(&app_handle, path, bytes_base64, &filename, &kind)?;
    let detected = detect_office_apps(&kind);

    let chosen = match app_id.as_deref().map(str::trim).filter(|s| !s.is_empty()) {
        Some(requested_id) => detected
            .apps
            .iter()
            .find(|app| app.id == requested_id || app.name.eq_ignore_ascii_case(requested_id))
            .cloned(),
        None => detected
            .apps
            .iter()
            .find(|app| !app.is_preview_only)
            .or_else(|| detected.apps.first())
            .cloned(),
    };

    let requires_applescript_export = chosen
        .as_ref()
        .map(|app| app.requires_applescript_export)
        .unwrap_or(false);
    let app_used = launch_app(&target_path, chosen.as_ref())?;

    state.watch_path(app_handle, target_path.clone());

    Ok(ExternalOfficeOpenResult {
        watched_path: target_path.to_string_lossy().into_owned(),
        app_used,
        requires_applescript_export,
    })
}

#[tauri::command]
pub fn external_office_check_lock(path: String) -> Result<ExternalOfficeLockStatus, String> {
    let trimmed = path.trim();
    if trimmed.is_empty() {
        return Err("path must not be empty".to_string());
    }
    Ok(check_lock_status_path(Path::new(trimmed)))
}

#[tauri::command]
pub fn external_office_safe_save(
    state: State<'_, Arc<ExternalOfficeState>>,
    path: String,
    bytes_base64: String,
) -> Result<ExternalOfficeSafeSaveResult, String> {
    let trimmed = path.trim();
    if trimmed.is_empty() {
        return Err("path must not be empty".to_string());
    }
    let bytes = base64_decode(&bytes_base64)?;
    safe_save_impl(Path::new(trimmed), &bytes, Some(state.inner().as_ref()))
}

#[tauri::command]
pub fn external_office_export_iwork(
    app_name: String,
    target_path: String,
    kind: String,
) -> Result<ExternalOfficeExportResult, String> {
    #[cfg(target_os = "macos")]
    {
        let norm_kind = normalize_kind(&kind);
        let (resolved_app, export_format) = match (app_name.trim().to_ascii_lowercase().as_str(), norm_kind.as_str()) {
            ("keynote" | "apple-keynote", _) | ("", "pptx") => ("Keynote", "Microsoft PowerPoint"),
            ("numbers" | "apple-numbers", _) | ("", "xlsx") => ("Numbers", "Microsoft Excel"),
            ("pages" | "apple-pages", _) | ("", "docx") => ("Pages", "Microsoft Word"),
            _ => {
                return Err(format!(
                    "unsupported iWork app/kind combination: app='{app_name}', kind='{kind}'"
                ));
            }
        };

        let target = PathBuf::from(target_path.trim());
        if target.as_os_str().is_empty() {
            return Err("targetPath must not be empty".to_string());
        }
        if let Some(parent) = target.parent() {
            if !parent.as_os_str().is_empty() {
                fs::create_dir_all(parent)
                    .map_err(|e| format!("failed to create export directory: {e}"))?;
            }
        }

        let escaped_path = target
            .to_string_lossy()
            .replace('\\', "\\\\")
            .replace('"', "\\\"");
        let script = format!(
            "tell application \"{resolved_app}\"\n\
             if (count of documents) is 0 then error \"No open document in {resolved_app}\"\n\
             export front document to (POSIX file \"{escaped_path}\") as {export_format}\n\
             end tell"
        );

        let output = Command::new("/usr/bin/osascript")
            .arg("-e")
            .arg(&script)
            .output()
            .map_err(|e| format!("failed to execute osascript: {e}"))?;

        if !output.status.success() {
            let stderr = String::from_utf8_lossy(&output.stderr).trim().to_string();
            return Err(format!(
                "iWork AppleScript export failed for {resolved_app}: {stderr}"
            ));
        }

        let bytes = fs::read(&target)
            .map_err(|e| format!("failed to read exported iWork file: {e}"))?;

        Ok(ExternalOfficeExportResult {
            bytes_base64: base64_encode(&bytes),
            exported_path: target.to_string_lossy().into_owned(),
            app_name: resolved_app.to_string(),
        })
    }

    #[cfg(not(target_os = "macos"))]
    {
        let _ = (app_name, target_path, kind);
        Err("Apple iWork AppleScript export is only supported on macOS".to_string())
    }
}

#[tauri::command]
pub fn external_office_quicklook(
    app_handle: AppHandle,
    path: Option<String>,
    bytes_base64: Option<String>,
    filename: String,
) -> Result<String, String> {
    #[cfg(target_os = "macos")]
    {
        if !Path::new("/usr/bin/qlmanage").exists() {
            return Err("macOS Quick Look (/usr/bin/qlmanage) is not available".to_string());
        }
        let ext = Path::new(&filename)
            .extension()
            .and_then(|s| s.to_str())
            .unwrap_or("");
        let target_path = materialize_path(&app_handle, path, bytes_base64, &filename, ext)?;
        Command::new("/usr/bin/qlmanage")
            .arg("-p")
            .arg(&target_path)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()
            .map_err(|e| format!("failed to launch Quick Look: {e}"))?;
        Ok(target_path.to_string_lossy().into_owned())
    }

    #[cfg(not(target_os = "macos"))]
    {
        let _ = (app_handle, path, bytes_base64, filename);
        Err("Quick Look is only supported on macOS".to_string())
    }
}

// ---------------------------------------------------------------------------
// Unit Tests
// ---------------------------------------------------------------------------

#[cfg(test)]
mod tests {
    use super::*;

    fn temp_test_dir(label: &str) -> PathBuf {
        let nanos = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|d| d.as_nanos())
            .unwrap_or(0);
        let dir = std::env::temp_dir().join(format!(
            "hd2lab_ext_office_{label}_{}_{nanos}",
            std::process::id()
        ));
        fs::create_dir_all(&dir).expect("create temp test dir");
        dir
    }

    #[test]
    fn base64_roundtrip_all_padding_cases() {
        let cases: &[&[u8]] = &[
            b"",
            b"a",
            b"ab",
            b"abc",
            b"Hello, External Office Bridge!",
            &[0x00, 0x01, 0x02, 0xfe, 0xff, 0x50, 0x4b, 0x03, 0x04],
        ];
        for &payload in cases {
            let encoded = base64_encode(payload);
            let decoded = base64_decode(&encoded).expect("decode should succeed");
            assert_eq!(decoded.as_slice(), payload);
        }
        assert!(base64_decode("abc").is_err());
        assert!(base64_decode("ab!d").is_err());
    }

    #[test]
    fn detects_ms_office_and_libreoffice_lock_files() {
        let dir = temp_test_dir("locks");
        let doc = dir.join("deck.pptx");
        fs::write(&doc, b"pptx-bytes").unwrap();

        let unlocked = check_lock_status_path(&doc);
        assert!(!unlocked.locked);
        assert!(unlocked.lock_file.is_none());

        // MS Office ~$ lock file
        let ms_lock = dir.join("~$deck.pptx");
        fs::write(&ms_lock, b"lock").unwrap();
        let locked_ms = check_lock_status_path(&doc);
        assert!(locked_ms.locked);
        assert_eq!(
            locked_ms.lock_file.as_deref(),
            Some(ms_lock.to_string_lossy().as_ref())
        );
        assert_eq!(locked_ms.reason.as_deref(), Some("ms_office_lock_file"));
        fs::remove_file(&ms_lock).unwrap();

        // LibreOffice .~lock.<filename># lock file
        let lo_lock = dir.join(".~lock.deck.pptx#");
        fs::write(&lo_lock, b"lo-lock").unwrap();
        let locked_lo = check_lock_status_path(&doc);
        assert!(locked_lo.locked);
        assert_eq!(locked_lo.reason.as_deref(), Some("libreoffice_lock_file"));

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn safe_save_stages_rev2_and_rev3_when_locked() {
        let dir = temp_test_dir("staged");
        let doc = dir.join("budget.xlsx");
        fs::write(&doc, b"original-v1").unwrap();

        // Create MS Office lock file
        let lock_file = dir.join("~$budget.xlsx");
        fs::write(&lock_file, b"locked").unwrap();

        // First safe save while locked -> budget.rev2.xlsx
        let res1 = safe_save_impl(&doc, b"staged-v2", None).expect("first staged save");
        assert_eq!(res1.status, "staged");
        assert_eq!(res1.reason.as_deref(), Some("locked"));
        let rev2 = dir.join("budget.rev2.xlsx");
        assert_eq!(
            res1.staged_path.as_deref(),
            Some(rev2.to_string_lossy().as_ref())
        );
        assert_eq!(fs::read(&rev2).unwrap(), b"staged-v2");
        assert_eq!(fs::read(&doc).unwrap(), b"original-v1");

        // Second safe save while still locked -> budget.rev3.xlsx
        let res2 = safe_save_impl(&doc, b"staged-v3", None).expect("second staged save");
        assert_eq!(res2.status, "staged");
        let rev3 = dir.join("budget.rev3.xlsx");
        assert_eq!(
            res2.staged_path.as_deref(),
            Some(rev3.to_string_lossy().as_ref())
        );
        assert_eq!(fs::read(&rev3).unwrap(), b"staged-v3");

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn safe_save_writes_atomically_when_unlocked() {
        let dir = temp_test_dir("atomic");
        let doc = dir.join("report.docx");
        fs::write(&doc, b"old-content").unwrap();

        let res = safe_save_impl(&doc, b"new-atomic-content", None).expect("atomic save");
        assert_eq!(res.status, "saved");
        assert!(res.staged_path.is_none());
        assert!(res.reason.is_none());
        assert_eq!(fs::read(&doc).unwrap(), b"new-atomic-content");

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn detect_office_apps_returns_host_os_and_valid_entries() {
        let result = external_office_detect("pptx".to_string()).expect("detect should succeed");
        #[cfg(target_os = "macos")]
        {
            assert_eq!(result.os, "macos");
            // macOS always has Quick Look at /usr/bin/qlmanage unless stripped
            if Path::new("/usr/bin/qlmanage").exists() {
                assert!(result.apps.iter().any(|a| a.id == "macos-quicklook" && a.is_preview_only));
            }
        }
        #[cfg(target_os = "windows")]
        {
            assert_eq!(result.os, "windows");
            assert!(!result.apps.is_empty());
        }
        #[cfg(target_os = "linux")]
        {
            assert_eq!(result.os, "linux");
        }

        if !result.apps.is_empty() {
            assert_eq!(result.apps.iter().filter(|a| a.is_default).count(), 1);
            for app in &result.apps {
                assert_eq!(app.kind, "pptx");
                assert!(!app.id.is_empty());
                assert!(!app.name.is_empty());
            }
        }
    }
}
