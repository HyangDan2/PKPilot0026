// Tauri v2 엔트리포인트 — WO-0000B 준비 스캐폴드.
// 이번 Gate에서는 빌드하지 않는다(Rust 툴체인 없음). Gate B2에서 명령(IPC)을 붙인다.

#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

fn main() {
    tauri::Builder::default()
        .run(tauri::generate_context!())
        .expect("failed to launch HD2Lab Office");
}
