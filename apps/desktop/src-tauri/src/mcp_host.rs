//! R2.0 P1-1 — Office MCP 네이티브 호스트 sidecar 브리지.
//!
//! Workbench(WebView)의 `createTauriHostTransport()`가 부르는 `mcp_host_call` 명령을 여기서 받아
//! 호스트 sidecar 프로세스(`apps/desktop/host/office-mcp-host.ts`)와 JSON-line 으로 중계한다.
//! 호스트는 Pickle A의 Office 모듈을 frozen MCPilot0001 Runtime 에 올린 실제 MCP 서버를 child
//! process 로 띄우고, 승인 요청을 `pkpilot-mcp-host-event` 이벤트로 WebView 에 밀어 보낸다.
//!
//! - Rust 는 프로세스 경계·JSON-line 중계만 한다(문서 처리 로직 없음 — WO-0005B 원칙 그대로).
//! - 호스트 실행 파일은 환경 변수로만 지정한다(공개 레포에 로컬 경로 하드코딩 없음):
//!     PKPILOT_MCP_HOST_NODE    Node 실행 파일(기본 `node`)
//!     PKPILOT_MCP_HOST_SCRIPT  호스트 엔트리 스크립트(필수 — 없으면 `NATIVE_HOST_UNAVAILABLE`)
//!     PKPILOT_MCP_HOST_ARGS    추가 인자 JSON 배열(선택)
//!     PKPILOT_MCP_HOST_CWD     작업 디렉터리(선택)
//!   `MCPILOT_DIR` 등 호스트가 쓰는 나머지 환경은 프로세스 환경을 그대로 상속한다.
//! - 이 코드는 컨테이너에 Rust 툴체인이 없어 `cargo check` 를 실행하지 못했다(NOT RUN — 보고서 참조).

use std::collections::HashMap;
use std::io::{BufRead, BufReader, Write};
use std::process::{Child, ChildStdin, Command, Stdio};
use std::sync::mpsc::{self, Sender};
use std::sync::{Arc, Mutex};
use std::time::Duration;

use serde_json::{json, Value};
use tauri::{AppHandle, Emitter, Manager};

/// 호스트가 보낸 이벤트(승인 요청 등)를 WebView 로 올리는 Tauri 이벤트 이름.
pub const HOST_EVENT_NAME: &str = "pkpilot-mcp-host-event";
const CALL_TIMEOUT: Duration = Duration::from_secs(120);

fn error_envelope(code: &str, message: impl Into<String>) -> Value {
    json!({
        "code": code,
        "message": message.into(),
        "recoverable": true,
        "documentUnchanged": true,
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

fn spawn_host(app: &AppHandle) -> Result<HostProcess, Value> {
    let node = std::env::var("PKPILOT_MCP_HOST_NODE").unwrap_or_else(|_| "node".to_string());
    let script = std::env::var("PKPILOT_MCP_HOST_SCRIPT").map_err(|_| {
        error_envelope(
            "NATIVE_HOST_UNAVAILABLE",
            "PKPILOT_MCP_HOST_SCRIPT is not configured — native MCP host sidecar is unavailable",
        )
    })?;
    let extra_args: Vec<String> = std::env::var("PKPILOT_MCP_HOST_ARGS")
        .ok()
        .and_then(|raw| serde_json::from_str::<Vec<String>>(&raw).ok())
        .unwrap_or_default();

    let mut command = Command::new(node);
    command.arg(script).args(extra_args);
    command
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::inherit());
    if let Ok(cwd) = std::env::var("PKPILOT_MCP_HOST_CWD") {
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
        let stale = match guard.as_ref() {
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
