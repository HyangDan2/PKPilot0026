// Tauri v2 엔트리포인트 — WO-0005B 데스크톱 셸 (+ R2.0 P1-1 선택 모듈 네이티브 호스트 브리지).
//
// Office 처리 로직은 여기에 없다. 문서 생성·편집·내보내기는 웹과 같은 TypeScript
// 엔진(`apps/workbench` 번들)이 WebView에서 그대로 실행하고, 이 프로세스는
//   - 웹 자산을 WebView에 올리고(오프라인, 외부 요청 없음)
//   - 파일 선택/저장 대화상자와 FS 플러그인을 붙이고
//   - OS 드롭으로 들어온 경로만 FS 스코프에 허용한다.
//   - R2.0 P1-1: `mcp_host_call` 명령으로 네이티브 MCP 호스트 sidecar(별도 프로세스)와
//     JSON-line RPC를 중계하고, 호스트 이벤트(승인 요청 등)를 WebView로 emit한다(mcp_host.rs).
// 만 한다.

#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::path::Path;
use std::sync::Arc;

use tauri::{Manager, WindowEvent};
use tauri_plugin_fs::FsExt;

mod external_office;
mod mcp_host;

/// 앱이 여는 문서 확장자 — 드롭 경로도 이 목록만 스코프에 넣는다.
const OFFICE_EXTENSIONS: [&str; 3] = ["xlsx", "pptx", "docx"];

fn is_office_document(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| OFFICE_EXTENSIONS.contains(&extension.to_ascii_lowercase().as_str()))
        .unwrap_or(false)
}

fn main() {
    let app = tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
        // R2.0 P1-1 — 네이티브 MCP 호스트 sidecar 상태(호스트 프로세스·대기 요청).
        .manage(Arc::new(mcp_host::McpHostState::default()))
        // Order 3 — 외부 Office 네이티브 브리지 감시자 상태.
        .manage(Arc::new(external_office::ExternalOfficeState::default()))
        .invoke_handler(tauri::generate_handler![
            mcp_host::mcp_host_call,
            external_office::external_office_detect,
            external_office::external_office_open,
            external_office::external_office_check_lock,
            external_office::external_office_safe_save,
            external_office::external_office_export_iwork,
            external_office::external_office_quicklook,
        ])
        .setup(|app| {
            let handle = app.handle().clone();
            if let Some(window) = app.get_webview_window("main") {
                window.on_window_event(move |event| {
                    let WindowEvent::DragDrop(tauri::DragDropEvent::Drop { paths, .. }) = event else {
                        return;
                    };
                    for path in paths {
                        if !is_office_document(path) {
                            continue;
                        }
                        // 사용자가 직접 끌어다 놓은 문서만, 이번 실행 동안만 읽을 수 있다.
                        if let Some(scope) = handle.try_fs_scope() {
                            let _ = scope.allow_file(path);
                        }
                    }
                });
            }
            Ok(())
        })
        .build(tauri::generate_context!())
        .expect("failed to build HD2Lab Office");

    app.run(|app_handle, event| {
        if let tauri::RunEvent::Exit = event {
            mcp_host::shutdown(app_handle);
            external_office::shutdown(app_handle);
        }
    });
}
