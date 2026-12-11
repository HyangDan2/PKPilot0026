# `apps/desktop` — Tauri v2 데스크톱 셸

**소유: Pickle B · 상태: WO-0005B 구현 완료(패키징은 CI에서 실측)**

웹 워크벤치(`apps/workbench`)를 **같은 React UI + 같은 TypeScript Office 엔진** 그대로
데스크톱 창에 올린다. 문서 처리 로직은 Rust에 없다 — Rust 쪽은 WebView·대화상자·파일
접근 권한만 담당한다.

## 구성

| 파일 | 역할 |
| --- | --- |
| `src-tauri/tauri.conf.json` | 창·CSP·번들(NSIS/MSI, DMG/APP)·`frontendDist` = `apps/workbench/dist` |
| `src-tauri/Cargo.toml` | `tauri` 2 · `tauri-plugin-dialog` · `tauri-plugin-fs` |
| `src-tauri/src/main.rs` | 플러그인 등록 + OS 드롭 경로만 FS 스코프에 허용 |
| `src-tauri/capabilities/default.json` | `dialog:allow-open/save`, `fs:allow-read/write-file`, 스코프 = 문서·바탕화면·다운로드 |
| `src-tauri/icons/` | 32/128/256 PNG · `icon.ico` · `icon.icns` (`npx tauri icon`) |
| `icons-src/app-icon.png` | 아이콘 원본(1024×1024) |

## 빌드

```bash
npm ci
npm run build --workspace @pkpilot0026/workbench      # 웹과 같은 정적 번들(base './')
npm run tauri --workspace @pkpilot0026/desktop -- build   # tauri build (호스트 OS)
```

- `beforeBuildCommand`가 `apps/workbench`를 다시 빌드한다. Tauri가 주입하는
  `TAURI_ENV_PLATFORM` 때문에 Vite `base`가 `./`로 바뀐다(웹 배포는 `/PKPilot0026/` 유지).
- Windows: `nsis`(.exe 설치 관리자)·`msi` / macOS: `app`·`dmg`.
- CI: `.github/workflows/desktop.yml` — windows-latest·macos-latest에서 실제 빌드와
  아티팩트 크기·sha256 실측, ubuntu에서 웹↔데스크톱 파일 접근 패리티.

## 파일 접근 계약 (B501·B505)

```
apps/workbench/src/lib/platform/file-access.ts   계약 + 웹/데스크톱 어댑터(순수 TS)
apps/workbench/src/lib/platform/tauri-bridge.ts  @tauri-apps/* 플러그인 → DesktopBridge (동적 import)
```

- 웹: 숨은 input + 다운로드 앵커.
- 데스크톱: `dialog.open/save` + `fs.readFile/writeFile`, 드롭은 `onDragDropEvent` 경로.
- 대화상자로 고른 경로는 Tauri가 실행 중에만 FS 스코프에 추가한다. OS 드롭으로 들어온
  경로는 `main.rs`가 Office 확장자만 스코프에 넣는다.
- 오프라인: 외부 요청이 없다(CSP `default-src 'self'`, IPC만 허용). 로컬 HTTP 서버도 쓰지 않는다.
