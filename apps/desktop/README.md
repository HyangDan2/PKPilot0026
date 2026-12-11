# `apps/desktop` — Tauri v2 준비 스캐폴드

**소유: Pickle B · 상태: PREP ONLY (빌드하지 않음)**

WO-0000B는 데스크톱 껍데기의 **자리와 계약**만 잡는다. Rust 툴체인·서명·설치 패키지는
Gate B2(데스크톱 파일 IO)에서 다룬다.

## 구성

| 파일 | 역할 |
| --- | --- |
| `src-tauri/tauri.conf.json` | Tauri v2 설정(창 크기, 번들 식별자, 개발 URL) |
| `src-tauri/Cargo.toml` | Rust 매니페스트(placeholder, 의존성 미고정) |
| `src-tauri/src/main.rs` | 엔트리포인트(웹뷰에 워크벤치를 띄우는 최소 골격) |
| `src-tauri/capabilities/default.json` | Tauri v2 권한(capability) 선언 |

## 웹 자산

Tauri는 `apps/workbench`의 Vite 빌드 산출물(`apps/workbench/dist`)을 정적 자산으로 쓴다.
`beforeDevCommand`/`beforeBuildCommand`가 워크스페이스 루트에서 `npm run build`를 호출한다.

## 이번 Gate에서 하지 않은 것

- `cargo build` / `tauri build` — 컨테이너에 Rust 툴체인이 없다. **NOT RUN**.
- 코드 서명·자동 업데이트·설치 관리자 — Gate B2 이후.
