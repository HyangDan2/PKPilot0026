//! R2.0 P1-1 — Office MCP 네이티브 호스트 sidecar 브리지(+ 설치 가능한 제품 경계).
//!
//! Workbench(WebView)의 `createTauriHostTransport()`가 부르는 `mcp_host_call` 명령을 여기서 받아
//! 호스트 sidecar 프로세스(`office-mcp-host`)와 JSON-line 으로 중계한다.
//! 호스트는 Pickle A의 Office 모듈을 frozen MCPilot0001 Runtime 에 올린 실제 MCP 서버를 child
//! process 로 띄우고, 승인 요청을 `pkpilot-mcp-host-event` 이벤트로 WebView 에 밀어 보낸다.
//!
//! - Rust 는 프로세스 경계·JSON-line 중계만 한다(문서 처리 로직 없음 — WO-0005B 원칙 그대로).
//! - **선택 모듈은 Office 설치본에 강제 번들되지 않는다.** `npm run pack:mcp-module` 이 만든 독립 배포 아카이브
//!   (`hd2lab-office-mcp-module-<version>.tar.gz`)를 압축 해제한 뒤 아카이브 안의
//!   `node cli/office-mcp-module.mjs install` 이 OS 표준 사용자 앱 데이터 경로에 설치하면, 환경 변수 없이도 아래
//!   기본 탐색 순서로 호스트를 찾아 기동한다:
//!       1) `<app_data_dir>/mcp-module`   (app_data_dir = 데이터 디렉터리/`io.hd2lab.office`)
//!       2) `<resource_dir>/mcp-module`   (설치 관리자가 앱 리소스에 함께 넣은 경우)
//!   그 뒤 `<module dir>/manifest.json` 의 `entryPoint` 를 실행한다.
//! - 개발/테스트용 override(기본 탐색보다 우선):
//!     PKPILOT_MCP_HOST_SCRIPT  호스트 엔트리 스크립트(예: apps/desktop/host/office-mcp-host.ts)
//!     PKPILOT_MCP_HOST_NODE    Node 실행 파일(기본 `node`)
//!     PKPILOT_MCP_HOST_ARGS    추가 인자 JSON 배열(선택)
//!     PKPILOT_MCP_HOST_CWD     작업 디렉터리(선택)
//!   `MCPILOT_DIR` 등 호스트가 쓰는 나머지 환경은 프로세스 환경을 그대로 상속한다.
//! - 설치 경계 상태 코드(한국어 메시지 + details) — `apps/desktop/host/install-boundary.ts` 와 같은 표:
//!     MCP_MODULE_NOT_INSTALLED · MCP_MODULE_MANIFEST_INVALID · MCP_MODULE_CORRUPT ·
//!     MCP_RUNTIME_MISSING · MCP_RUNTIME_INCOMPATIBLE · MCP_SDK_MISSING · MCP_SDK_INCOMPATIBLE
//!   거짓 연결·폴백 성공은 없다(손상된 사용자 설치를 앱 리소스로 조용히 대체하지 않는다).
//! - private SDK(frozen MCPilot0001) 원본은 복사·번들하지 않는다. 런타임에 `MCPILOT_DIR` 환경 변수
//!   또는 설치 시 기록한 `<module dir>/local.json` 의 `frozenSdkDir` 를 쓴다.
//! - Rust 는 호스트를 실행하기 **전에** 매니페스트 모양·엔트리 존재·Node 런타임 버전·파일 sha256
//!   무결성(`node:crypto`)·frozen SDK 엔트리/호환 범위를 확인한다. 호스트 런타임도 같은 규칙을 한 번 더
//!   검사한다(install-boundary.ts).

use std::cmp::Ordering;
use std::collections::HashMap;
use std::io::{BufRead, BufReader, Write};
use std::path::{Path, PathBuf};
use std::process::{Child, ChildStdin, Command, Stdio};
use std::sync::mpsc::{self, Sender};
use std::sync::{Arc, Mutex};
use std::time::Duration;

use serde_json::{json, Value};
use tauri::{AppHandle, Emitter, Manager};

/// 호스트가 보낸 이벤트(승인 요청 등)를 WebView 로 올리는 Tauri 이벤트 이름.
pub const HOST_EVENT_NAME: &str = "pkpilot-mcp-host-event";
const CALL_TIMEOUT: Duration = Duration::from_secs(120);

const MCP_MODULE_DIR_NAME: &str = "mcp-module";
const MCP_MODULE_MANIFEST_FILE: &str = "manifest.json";
const MCP_MODULE_LOCAL_CONFIG_FILE: &str = "local.json";

/// 매니페스트의 모든 파일 sha256 을 `node:crypto` 로 대조하는 인라인 스크립트(저장소 파일 의존 없음).
/// `PKPILOT_VERIFY_MODULE_DIR` = 설치된 선택 모듈 디렉터리. 불일치 목록을 stdout JSON 으로 내고 1 로 끝난다.
const VERIFY_HASHES_SCRIPT: &str = r#"const fs=require('node:fs'),crypto=require('node:crypto'),path=require('node:path');
const dir=process.env['PKPILOT_VERIFY_MODULE_DIR']||'';
try{
  const manifest=JSON.parse(fs.readFileSync(path.join(dir,'manifest.json'),'utf8'));
  const bad=[];
  for(const file of (manifest.files||[])){
    let actual=null;
    try{ actual=crypto.createHash('sha256').update(fs.readFileSync(path.join(dir,file.path))).digest('hex'); }catch(error){ actual='missing'; }
    if(actual!==file.sha256) bad.push({path:file.path,expected:file.sha256,actual:actual});
  }
  if(bad.length>0){ process.stdout.write(JSON.stringify(bad)); process.exit(1); }
  process.exit(0);
}catch(error){ process.stdout.write(String((error&&error.message)||error)); process.exit(2); }
"#;

fn error_envelope(code: &str, message: impl Into<String>) -> Value {
    json!({
        "code": code,
        "message": message.into(),
        "recoverable": true,
        "documentUnchanged": true,
    })
}

/// 설치 경계 오류 봉투 — 구조화 코드 + 한국어 메시지 + `details`(탐색 경로·이유 등).
fn boundary_error(code: &str, message: impl Into<String>, details: Value) -> Value {
    json!({
        "code": code,
        "message": message.into(),
        "recoverable": true,
        "documentUnchanged": true,
        "details": details,
    })
}

#[derive(Default)]
pub struct McpHostState {
    inner: Mutex<Option<HostProcess>>,
}

struct HostProcess {
    child: Child,
    stdin: ChildStdin,
    pending: Arc<Mutex<HashMap<u64, Sender<Value>>>>,
    next_id: u64,
}

/* ------------------------------------------------------------------------- */
/* 설치 경계 — 기본 탐색 경로 · 매니페스트 · 런타임 · SDK · 무결성              */
/* ------------------------------------------------------------------------- */

struct HostLaunch {
    node: String,
    script: PathBuf,
    args: Vec<String>,
    cwd: Option<PathBuf>,
}

/// 개발/테스트용 override — `PKPILOT_MCP_HOST_SCRIPT` 가 있으면 기본 탐색을 대체한다.
fn dev_override_launch() -> Option<HostLaunch> {
    let script = std::env::var("PKPILOT_MCP_HOST_SCRIPT").ok()?;
    if script.is_empty() {
        return None;
    }
    let node = std::env::var("PKPILOT_MCP_HOST_NODE").unwrap_or_else(|_| "node".to_string());
    let extra_args: Vec<String> = std::env::var("PKPILOT_MCP_HOST_ARGS")
        .ok()
        .and_then(|raw| serde_json::from_str::<Vec<String>>(&raw).ok())
        .unwrap_or_default();
    let cwd = std::env::var("PKPILOT_MCP_HOST_CWD")
        .ok()
        .filter(|value| !value.is_empty())
        .map(PathBuf::from);
    Some(HostLaunch {
        node,
        script: PathBuf::from(script),
        args: extra_args,
        cwd,
    })
}

/// 기본 탐색 순서: 1) `<app_data_dir>/mcp-module` 2) `<resource_dir>/mcp-module`.
fn module_search_dirs(app: &AppHandle) -> Vec<PathBuf> {
    let mut dirs: Vec<PathBuf> = Vec::new();
    if let Ok(app_data_dir) = app.path().app_data_dir() {
        dirs.push(app_data_dir.join(MCP_MODULE_DIR_NAME));
    }
    if let Ok(resource_dir) = app.path().resource_dir() {
        let candidate = resource_dir.join(MCP_MODULE_DIR_NAME);
        if !dirs.contains(&candidate) {
            dirs.push(candidate);
        }
    }
    dirs
}

fn resolve_host_launch(app: &AppHandle) -> Result<HostLaunch, Value> {
    if let Some(launch) = dev_override_launch() {
        return Ok(launch);
    }
    resolve_installed_module(app)
}

fn resolve_installed_module(app: &AppHandle) -> Result<HostLaunch, Value> {
    let candidates = module_search_dirs(app);
    let searched: Vec<String> = candidates
        .iter()
        .map(|dir| dir.to_string_lossy().into_owned())
        .collect();
    for dir in &candidates {
        let manifest_path = dir.join(MCP_MODULE_MANIFEST_FILE);
        if manifest_path.is_file() {
            return launch_spec_for_module(dir, &manifest_path);
        }
    }
    Err(boundary_error(
        "MCP_MODULE_NOT_INSTALLED",
        "선택 모듈(Office MCP Module)이 설치되어 있지 않습니다 — 표준 설치 경로에서 manifest.json 을 찾지 못했습니다. 압축 해제한 선택 모듈의 `node cli/office-mcp-module.mjs install` 로 설치하세요.",
        json!({ "searchedPaths": searched }),
    ))
}

fn is_safe_relative_path(value: &str) -> bool {
    if value.is_empty() || value.contains('\\') || value.contains('\0') || value.starts_with('/') {
        return false;
    }
    let path = Path::new(value);
    if path.is_absolute() {
        return false;
    }
    value
        .split('/')
        .all(|segment| !segment.is_empty() && segment != "." && segment != ".." && !segment.contains(':'))
}

fn launch_spec_for_module(dir: &Path, manifest_path: &Path) -> Result<HostLaunch, Value> {
    let dir_text = dir.to_string_lossy().into_owned();
    let raw = match std::fs::read_to_string(manifest_path) {
        Ok(raw) => raw,
        Err(_) => {
            return Err(boundary_error(
                "MCP_MODULE_MANIFEST_INVALID",
                "설치된 선택 모듈의 manifest.json 을 읽지 못했습니다 — 다시 설치하세요.",
                json!({ "moduleDir": dir_text, "reason": "manifest-unreadable" }),
            ))
        }
    };
    let manifest: Value = match serde_json::from_str(&raw) {
        Ok(value) => value,
        Err(_) => {
            return Err(boundary_error(
                "MCP_MODULE_MANIFEST_INVALID",
                "설치된 선택 모듈의 manifest.json 이 손상되었습니다(JSON 파싱 실패) — 다시 설치하세요.",
                json!({ "moduleDir": dir_text, "reason": "manifest-not-json" }),
            ))
        }
    };

    let entry_point = manifest.get("entryPoint").and_then(Value::as_str).unwrap_or("");
    let schema_ok = manifest.get("schemaVersion").and_then(Value::as_u64) == Some(1);
    let files_ok = manifest
        .get("files")
        .and_then(Value::as_array)
        .map(|files| {
            !files.is_empty()
                && files.iter().all(|file| {
                    file.get("path").and_then(Value::as_str).map(is_safe_relative_path).unwrap_or(false)
                        && file.get("sha256").and_then(Value::as_str).map(|hash| hash.len() == 64).unwrap_or(false)
                })
                && files.iter().any(|file| file.get("path").and_then(Value::as_str) == Some(entry_point))
        })
        .unwrap_or(false);
    let frozen_sdk_ok = manifest
        .get("frozenSdk")
        .and_then(|sdk| sdk.get("requiredEntries"))
        .and_then(Value::as_array)
        .map(|entries| {
            !entries.is_empty()
                && entries
                    .iter()
                    .all(|entry| entry.as_str().map(is_safe_relative_path).unwrap_or(false))
        })
        .unwrap_or(false);
    if !schema_ok || !is_safe_relative_path(entry_point) || !files_ok || !frozen_sdk_ok {
        return Err(boundary_error(
            "MCP_MODULE_MANIFEST_INVALID",
            "설치된 선택 모듈의 manifest.json 형식이 올바르지 않습니다(버전·엔트리포인트·해시 필드) — 다시 설치하세요.",
            json!({ "moduleDir": dir_text, "reason": "manifest-shape-invalid" }),
        ));
    }

    let host_path = dir.join(entry_point);
    if !host_path.is_file() {
        return Err(boundary_error(
            "MCP_MODULE_CORRUPT",
            "설치된 선택 모듈 파일이 빠졌습니다(매니페스트에 있으나 디스크에 없음) — 다시 설치하세요.",
            json!({ "moduleDir": dir_text, "entryPoint": entry_point, "reason": "entry-missing" }),
        ));
    }

    let node = std::env::var("PKPILOT_MCP_HOST_NODE")
        .ok()
        .filter(|value| !value.is_empty())
        .unwrap_or_else(|| "node".to_string());
    let runtime_range = manifest
        .get("runtime")
        .and_then(|runtime| runtime.get("node"))
        .and_then(Value::as_str)
        .unwrap_or("");
    let actual_node = match Command::new(&node).arg("--version").output() {
        Ok(output) if output.status.success() => String::from_utf8_lossy(&output.stdout)
            .trim()
            .trim_start_matches('v')
            .to_string(),
        _ => {
            return Err(boundary_error(
                "MCP_RUNTIME_MISSING",
                "Node.js 런타임을 찾지 못했습니다 — 선택 모듈 실행에 필요한 런타임 의존성이 없습니다.",
                json!({ "node": node, "requiredRange": runtime_range }),
            ))
        }
    };
    if !runtime_range.is_empty() && !satisfies_version_range(&actual_node, runtime_range) {
        return Err(boundary_error(
            "MCP_RUNTIME_INCOMPATIBLE",
            "Node.js 런타임 버전이 선택 모듈의 요구 버전보다 낮거나 맞지 않습니다 — 요구 범위의 Node.js 를 설치하세요.",
            json!({ "requiredRange": runtime_range, "actualVersion": actual_node }),
        ));
    }

    verify_module_hashes(&node, &dir_text)?;

    let sdk_dir = resolve_sdk_dir(dir, &dir_text)?;
    check_frozen_sdk(&sdk_dir, &manifest, &dir_text)?;

    Ok(HostLaunch {
        node,
        script: host_path,
        args: vec![
            "--module-dir".to_string(),
            dir_text,
            "--mcpilot-dir".to_string(),
            sdk_dir.to_string_lossy().into_owned(),
        ],
        cwd: Some(dir.to_path_buf()),
    })
}

/// 매니페스트의 모든 파일 sha256 을 호스트 실행 **전에** 확인한다(변조된 번들은 실행하지 않는다).
fn verify_module_hashes(node: &str, dir_text: &str) -> Result<(), Value> {
    let output = Command::new(node)
        .arg("-e")
        .arg(VERIFY_HASHES_SCRIPT)
        .env("PKPILOT_VERIFY_MODULE_DIR", dir_text)
        .output()
        .map_err(|_| {
            boundary_error(
                "MCP_RUNTIME_MISSING",
                "Node.js 런타임을 찾지 못했습니다 — 선택 모듈 실행에 필요한 런타임 의존성이 없습니다.",
                json!({ "node": node }),
            )
        })?;
    if output.status.success() {
        return Ok(());
    }
    let stdout = String::from_utf8_lossy(&output.stdout).trim().to_string();
    let tampered: Value = serde_json::from_str(&stdout).unwrap_or_else(|_| json!([]));
    Err(boundary_error(
        "MCP_MODULE_CORRUPT",
        "설치된 선택 모듈 파일이 매니페스트 해시와 일치하지 않습니다 — 다시 설치하세요.",
        json!({ "moduleDir": dir_text, "reason": "sha256-mismatch", "tampered": tampered }),
    ))
}

/// frozen SDK 경로: `MCPILOT_DIR` 환경 변수(개발/테스트 override) → `<module dir>/local.json` 의 `frozenSdkDir`.
fn resolve_sdk_dir(dir: &Path, dir_text: &str) -> Result<PathBuf, Value> {
    if let Ok(env_sdk) = std::env::var("MCPILOT_DIR") {
        if !env_sdk.is_empty() {
            return Ok(PathBuf::from(env_sdk));
        }
    }
    let local_path = dir.join(MCP_MODULE_LOCAL_CONFIG_FILE);
    if let Ok(raw) = std::fs::read_to_string(&local_path) {
        if let Ok(local) = serde_json::from_str::<Value>(&raw) {
            if let Some(sdk) = local.get("frozenSdkDir").and_then(Value::as_str) {
                if !sdk.is_empty() {
                    return Ok(PathBuf::from(sdk));
                }
            }
        }
    }
    Err(boundary_error(
        "MCP_SDK_MISSING",
        "frozen MCPilot0001 SDK 경로가 없습니다 — 설치 시 --sdk 로 기록하거나 MCPILOT_DIR 환경 변수를 설정하세요.",
        json!({ "moduleDir": dir_text, "reason": "sdk-path-unset" }),
    ))
}

fn check_frozen_sdk(sdk_dir: &Path, manifest: &Value, dir_text: &str) -> Result<(), Value> {
    let sdk_text = sdk_dir.to_string_lossy().into_owned();
    if !sdk_dir.exists() {
        return Err(boundary_error(
            "MCP_SDK_MISSING",
            "frozen MCPilot0001 SDK 경로를 찾지 못했습니다 — SDK 경로(local.json 의 frozenSdkDir 또는 MCPILOT_DIR)를 확인하세요.",
            json!({ "reason": "sdk-dir-missing", "sdkDir": sdk_text }),
        ));
    }
    let frozen = manifest.get("frozenSdk");
    let Some(entries) = frozen.and_then(|sdk| sdk.get("requiredEntries")).and_then(Value::as_array) else {
        return Err(boundary_error(
            "MCP_MODULE_MANIFEST_INVALID",
            "설치된 선택 모듈의 manifest.json 형식이 올바르지 않습니다(frozenSdk.requiredEntries) — 다시 설치하세요.",
            json!({ "moduleDir": dir_text, "reason": "manifest-shape-invalid" }),
        ));
    };
    let missing: Vec<&str> = entries
        .iter()
        .filter_map(Value::as_str)
        .filter(|entry| !sdk_dir.join(entry).exists())
        .collect();
    if !missing.is_empty() {
        return Err(boundary_error(
            "MCP_SDK_MISSING",
            "frozen MCPilot0001 SDK 의 필수 런타임 엔트리가 없습니다 — 빌드된 frozen SDK 체크아웃인지 확인하세요.",
            json!({ "reason": "sdk-entries-missing", "sdkDir": sdk_text, "missing": missing }),
        ));
    }
    let actual_version = std::fs::read_to_string(sdk_dir.join("packages/core/package.json"))
        .ok()
        .and_then(|raw| serde_json::from_str::<Value>(&raw).ok())
        .and_then(|pkg| pkg.get("version").and_then(Value::as_str).map(|version| version.to_string()));
    let Some(actual_version) = actual_version else {
        return Err(boundary_error(
            "MCP_SDK_MISSING",
            "frozen MCPilot0001 SDK 버전을 읽지 못했습니다(packages/core/package.json) — SDK 체크아웃을 확인하세요.",
            json!({ "reason": "sdk-version-unreadable", "sdkDir": sdk_text }),
        ));
    };
    let range = frozen
        .and_then(|sdk| sdk.get("compatibleRange"))
        .and_then(Value::as_str)
        .unwrap_or("");
    if !range.is_empty() && !satisfies_version_range(&actual_version, range) {
        return Err(boundary_error(
            "MCP_SDK_INCOMPATIBLE",
            "frozen MCPilot0001 SDK 버전이 선택 모듈의 호환 범위 밖입니다 — 호환되는 frozen SDK 를 사용하세요.",
            json!({
                "reason": "sdk-version-out-of-range",
                "sdkDir": sdk_text,
                "requiredRange": range,
                "actualVersion": actual_version,
            }),
        ));
    }
    Ok(())
}

/* ------------------------------------------------------------------------- */
/* semver 비교(범위: 공백 AND 절 `<op><version>`, 지원 op >=,>,<=,<,=)          */
/* ------------------------------------------------------------------------- */

struct Semver {
    major: u64,
    minor: u64,
    patch: u64,
    prerelease: Vec<String>,
}

fn parse_semver(raw: &str) -> Option<Semver> {
    let trimmed = raw.trim().trim_start_matches('v');
    let core_and_pre = trimmed.split('+').next()?;
    let (core, pre) = match core_and_pre.split_once('-') {
        Some((core_part, pre_part)) => (core_part, Some(pre_part)),
        None => (core_and_pre, None),
    };
    let mut parts = core.split('.');
    let major = parts.next()?.parse::<u64>().ok()?;
    let minor = parts.next()?.parse::<u64>().ok()?;
    let patch = parts.next()?.parse::<u64>().ok()?;
    if parts.next().is_some() {
        return None;
    }
    let prerelease = match pre {
        Some(pre_part) => pre_part
            .split('.')
            .filter(|identifier| !identifier.is_empty())
            .map(|identifier| identifier.to_string())
            .collect(),
        None => Vec::new(),
    };
    Some(Semver {
        major,
        minor,
        patch,
        prerelease,
    })
}

fn compare_prerelease_identifier(a: &str, b: &str) -> Ordering {
    match (a.parse::<u64>(), b.parse::<u64>()) {
        (Ok(left), Ok(right)) => left.cmp(&right),
        (Ok(_), Err(_)) => Ordering::Less,
        (Err(_), Ok(_)) => Ordering::Greater,
        (Err(_), Err(_)) => a.cmp(b),
    }
}

fn compare_semver(a: &Semver, b: &Semver) -> Ordering {
    let core = (a.major, a.minor, a.patch).cmp(&(b.major, b.minor, b.patch));
    if core != Ordering::Equal {
        return core;
    }
    match (a.prerelease.is_empty(), b.prerelease.is_empty()) {
        (true, true) => Ordering::Equal,
        (true, false) => Ordering::Greater,
        (false, true) => Ordering::Less,
        (false, false) => {
            for (left, right) in a.prerelease.iter().zip(b.prerelease.iter()) {
                let order = compare_prerelease_identifier(left, right);
                if order != Ordering::Equal {
                    return order;
                }
            }
            a.prerelease.len().cmp(&b.prerelease.len())
        }
    }
}

fn satisfies_version_range(version: &str, range: &str) -> bool {
    let Some(parsed) = parse_semver(version) else {
        return false;
    };
    let mut checked = false;
    for clause in range.split_whitespace() {
        checked = true;
        let (operator, target_raw) = if let Some(rest) = clause.strip_prefix(">=") {
            (">=", rest)
        } else if let Some(rest) = clause.strip_prefix("<=") {
            ("<=", rest)
        } else if let Some(rest) = clause.strip_prefix('>') {
            (">", rest)
        } else if let Some(rest) = clause.strip_prefix('<') {
            ("<", rest)
        } else if let Some(rest) = clause.strip_prefix('=') {
            ("=", rest)
        } else {
            ("=", clause)
        };
        let Some(target) = parse_semver(target_raw) else {
            return false;
        };
        let order = compare_semver(&parsed, &target);
        let satisfied = match operator {
            ">=" => order != Ordering::Less,
            ">" => order == Ordering::Greater,
            "<=" => order != Ordering::Greater,
            "<" => order == Ordering::Less,
            _ => order == Ordering::Equal,
        };
        if !satisfied {
            return false;
        }
    }
    checked
}

/* ------------------------------------------------------------------------- */
/* 호스트 프로세스                                                            */
/* ------------------------------------------------------------------------- */

fn spawn_host(app: &AppHandle) -> Result<HostProcess, Value> {
    let launch = resolve_host_launch(app)?;

    let mut command = Command::new(&launch.node);
    command.arg(&launch.script).args(&launch.args);
    command
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::inherit());
    if let Some(cwd) = &launch.cwd {
        command.current_dir(cwd);
    }

    let mut child = command.spawn().map_err(|error| {
        error_envelope(
            "NATIVE_HOST_UNAVAILABLE",
            format!("failed to spawn native MCP host: {error}"),
        )
    })?;
    let stdin = child.stdin.take().ok_or_else(|| {
        error_envelope("NATIVE_HOST_UNAVAILABLE", "native MCP host stdin is unavailable")
    })?;
    let stdout = child.stdout.take().ok_or_else(|| {
        error_envelope("NATIVE_HOST_UNAVAILABLE", "native MCP host stdout is unavailable")
    })?;

    let pending: Arc<Mutex<HashMap<u64, Sender<Value>>>> = Arc::new(Mutex::new(HashMap::new()));
    let pending_reader = Arc::clone(&pending);
    let app_handle = app.clone();

    // stdout 리더 스레드: id 가 있으면 응답, event 가 있으면 WebView 로 emit.
    std::thread::spawn(move || {
        let reader = BufReader::new(stdout);
        for line in reader.lines() {
            let Ok(line) = line else { break };
            let trimmed = line.trim();
            if trimmed.is_empty() {
                continue;
            }
            let Ok(message) = serde_json::from_str::<Value>(trimmed) else {
                continue;
            };
            if let Some(id) = message.get("id").and_then(Value::as_u64) {
                if let Ok(mut map) = pending_reader.lock() {
                    if let Some(sender) = map.remove(&id) {
                        let _ = sender.send(message);
                    }
                }
                continue;
            }
            if message.get("event").and_then(Value::as_str).is_some() {
                let payload = message.get("payload").cloned().unwrap_or(Value::Null);
                let _ = app_handle.emit(HOST_EVENT_NAME, payload);
            }
        }
        // stdout EOF — 호스트 프로세스가 끝났으니 대기 중 요청을 실패로 깨운다.
        if let Ok(mut map) = pending_reader.lock() {
            for (_, sender) in map.drain() {
                let _ = sender.send(json!({
                    "error": error_envelope("NATIVE_HOST_EXITED", "native MCP host exited")
                }));
            }
        }
    });

    Ok(HostProcess {
        child,
        stdin,
        pending,
        next_id: 0,
    })
}

fn call_host(
    state: &Arc<McpHostState>,
    app: &AppHandle,
    method: &str,
    params: Value,
) -> Result<Value, Value> {
    let (id, rx, write_result) = {
        let mut guard = state
            .inner
            .lock()
            .map_err(|_| error_envelope("HOST_ERROR", "native MCP host state lock poisoned"))?;
        let stale = match guard.as_mut() {
            None => true,
            Some(process) => match process.child.try_wait() {
                Ok(Some(_exit)) => true,
                Ok(None) => false,
                Err(_) => true,
            },
        };
        if stale {
            *guard = Some(spawn_host(app)?);
        }
        let process = guard
            .as_mut()
            .ok_or_else(|| error_envelope("NATIVE_HOST_UNAVAILABLE", "native MCP host is unavailable"))?;
        process.next_id += 1;
        let id = process.next_id;
        let (tx, rx) = mpsc::channel::<Value>();
        process
            .pending
            .lock()
            .map_err(|_| error_envelope("HOST_ERROR", "native MCP host pending lock poisoned"))?
            .insert(id, tx);
        let request = json!({ "id": id, "method": method, "params": params });
        let write_result = writeln!(process.stdin, "{request}").and_then(|_| process.stdin.flush());
        (id, rx, write_result)
    };

    if let Err(error) = write_result {
        // 쓰기 실패 — 다음 호출에서 새 프로세스로 다시 띄우도록 정리한다.
        if let Ok(mut guard) = state.inner.lock() {
            if let Some(mut process) = guard.take() {
                let _ = process.child.kill();
                let _ = process.child.wait();
            }
        }
        return Err(error_envelope(
            "NATIVE_HOST_UNAVAILABLE",
            format!("failed to write to native MCP host: {error}"),
        ));
    }

    let response = match rx.recv_timeout(CALL_TIMEOUT) {
        Ok(value) => value,
        Err(_) => {
            if let Ok(guard) = state.inner.lock() {
                if let Some(process) = guard.as_ref() {
                    if let Ok(mut map) = process.pending.lock() {
                        map.remove(&id);
                    }
                }
            }
            return Err(error_envelope(
                "HOST_TIMEOUT",
                format!("native MCP host did not answer {method} within timeout"),
            ));
        }
    };

    if let Some(error) = response.get("error") {
        return Err(error.clone());
    }
    Ok(response.get("result").cloned().unwrap_or(Value::Null))
}

/// Workbench → 호스트 sidecar 단일 진입점. 비동기 명령이지만 실제 I/O 는 blocking 스레드에서 한다.
#[tauri::command]
pub async fn mcp_host_call(
    app: AppHandle,
    method: String,
    params: Option<Value>,
) -> Result<Value, Value> {
    let state = app.state::<Arc<McpHostState>>().inner().clone();
    let app_handle = app.clone();
    let params = params.unwrap_or(Value::Null);
    tauri::async_runtime::spawn_blocking(move || call_host(&state, &app_handle, &method, params))
        .await
        .map_err(|error| error_envelope("HOST_ERROR", format!("native host call task failed: {error}")))?
}

/// 앱 종료 시 호스트 프로세스를 정리한다.
pub fn shutdown(app: &AppHandle) {
    let state = app.state::<Arc<McpHostState>>();
    let Ok(mut guard) = state.inner.lock() else {
        return;
    };
    if let Some(mut process) = guard.take() {
        let _ = writeln!(process.stdin, "{{\"id\":0,\"method\":\"shutdown\",\"params\":null}}");
        let _ = process.stdin.flush();
        let _ = process.child.kill();
        let _ = process.child.wait();
    }
}
