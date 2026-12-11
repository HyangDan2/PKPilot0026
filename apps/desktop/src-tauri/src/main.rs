// Tauri v2 엔트리포인트 — WO-0005B 데스크톱 셸.
//
// Office 처리 로직은 여기에 없다. 문서 생성·편집·내보내기는 웹과 같은 TypeScript
// 엔진(`apps/workbench` 번들)이 WebView에서 그대로 실행하고, 이 프로세스는
//   - 웹 자산을 WebView에 올리고(오프라인, 외부 요청 없음)
//   - 파일 선택/저장 대화상자와 FS 플러그인을 붙이고
//   - OS 드롭으로 들어온 경로만 FS 스코프에 허용한다.
// 만 한다.

#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::path::Path;

use tauri::{Manager, WindowEvent};
use tauri_plugin_fs::FsExt;

/// 앱이 여는 문서 확장자 — 드롭 경로도 이 목록만 스코프에 넣는다.
const OFFICE_EXTENSIONS: [&str; 3] = ["xlsx", "pptx", "docx"];

fn is_office_document(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| OFFICE_EXTENSIONS.contains(&extension.to_ascii_lowercase().as_str()))
        .unwrap_or(false)
}

fn main() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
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
        .run(tauri::generate_context!())
        .expect("failed to launch HD2Lab Office");
}
