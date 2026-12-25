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
| `src-tauri/src/main.rs` | 플러그인 등록 + OS 드롭 경로만 FS 스코프에 허용 + `mcp_host_call` 명령 등록 |
| `src-tauri/src/mcp_host.rs` | R2.0 P1-1 — 네이티브 MCP 호스트 sidecar 프로세스 중계(JSON-line RPC · `pkpilot-mcp-host-event` emit) |
| `host/office-mcp-host.ts` | R2.0 P1-1 — 호스트 sidecar CLI(stdio JSON-line RPC). MCP 서버 child process를 띄우고 승인·허용 파일·연결 상태를 소유 |
| `host/office-mcp-server-child.ts` | 실제 MCP 서버 child process — A `office-mcp-module`을 frozen MCPilot0001 Runtime + stdio/loopback HTTP로 조립 |
| `host/host-core.ts` · `host/protocol.ts` | 호스트 코어(허용 파일 원장·승인 릴레이·문서 상태 추적·오류 봉투)와 RPC 타입 |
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

## R2.0 P1-1 — 네이티브 MCP 호스트 브리지 (선택 모듈)

Workbench의 `⋯ 더보기 → MCP 연동…` 패널은 `window.__PKPILOT_MCP_HOST__`(`OfficeMcpHostBridge`)가 있을 때만
동작한다. 데스크톱에서는 다음 경로로 그 제공자가 만들어진다:

```
Workbench(WebView) — apps/workbench/src/lib/mcp/tauri-host.ts
   invoke('mcp_host_call', {method, params})  ·  listen('pkpilot-mcp-host-event')
        │
apps/desktop/src-tauri/src/mcp_host.rs   (호스트 sidecar 프로세스 spawn·JSON-line 중계·이벤트 emit)
        │
apps/desktop/host/office-mcp-host.ts    (Sidecar: 허용 파일 원장 · 승인 릴레이 · 상태)
        │  별도 child process (stdio MCP transport / 옵션: loopback+Bearer HTTP)
apps/desktop/host/office-mcp-server-child.ts
   → frozen MCPilot0001 Runtime + @pkpilot0026/office-mcp-module (124 도구 · office@2.0.0)
```

- 호스트 실행 파일은 환경 변수로만 지정한다(로컬 경로 하드코딩 없음):
  `PKPILOT_MCP_HOST_SCRIPT`(필수, 예: `apps/desktop/host/office-mcp-host.ts` — Node 24+는 `node --import tsx …`),
  `PKPILOT_MCP_HOST_NODE`(기본 `node`), `PKPILOT_MCP_HOST_ARGS`(추가 인자 JSON 배열),
  `PKPILOT_MCP_HOST_CWD`(작업 디렉터리), `MCPILOT_DIR`(frozen MCPilot0001 체크아웃 — 호스트가 상속).
  설정이 없으면 `mcp_host_call` 은 `NATIVE_HOST_UNAVAILABLE` 오류를 돌려주고, Workbench는 브라우저 단독과
  같은 "네이티브 호스트 없음" 안내를 유지한다.
- 파일 열기/저장(`tauri-bridge.ts`)은 대화상자·드롭으로 고른 경로와 sha256을 호스트 원장(`noteOpenedFile`)에
  남긴다. MCP 허용 파일 등록(`addDocument`)은 이 원장과 지문이 일치하는 파일만 받는다.
- 승인: 모듈의 `approval` 훅이 자식 프로세스 → 제어 소켓 → 호스트 → `approval-request` 이벤트 → 실제 UI 승인
  상자(허용/거절) → `respondApproval` → 자식 훅으로 돌아간다.
- 자세한 계약·검증은 `docs/engineering-b/r20-p1-1-native-host/README.md`.
- 컨테이너에 Rust 툴체인·WebKitGTK가 없어 `cargo check`/실기 GUI는 **NOT RUN** 으로 보고된다(같은 이유로
  WO-0005B도 GUI 실행을 NOT RUN으로 분리했다). 호스트·MCP 경로는 Node/Playwright에서 실제 프로세스로 검증한다.

### 설치 가능한 제품 경계 — 선택 모듈 독립 설치(R2.0 P1-1 잔여 교정)

위 환경 변수는 **개발/테스트용 override** 다. 제품 설치본은 환경 변수 없이 아래 기본 탐색 경로로 선택 모듈을 찾는다.

```
1) <app_data_dir>/mcp-module        ← 선택 모듈 CLI `install` 기본 대상
     Windows %APPDATA%\io.hd2lab.office\mcp-module
     macOS   ~/Library/Application Support/io.hd2lab.office/mcp-module
     Linux   $XDG_DATA_HOME/io.hd2lab.office/mcp-module
2) <resource_dir>/mcp-module        ← 설치 관리자가 앱 리소스에 함께 넣은 경우
```

- 선택 모듈은 Office 설치본에 강제 번들되지 않는다. 개발자는 `npm run pack:mcp-module` 로
  `dist/mcp-module/hd2lab-office-mcp-module-2.0.0/`(host 2개 + `cli/office-mcp-module.mjs` + `manifest.json`)와
  `hd2lab-office-mcp-module-2.0.0.tar.gz`(+ `.sha256`)을 만든다.
- 최종 사용자는 배포 아카이브를 압축 해제한 뒤 **repo checkout·tsx·npm 없이 Node.js(>=20.19.0) 만으로**
  `node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs install --sdk <frozen MCPilot0001 경로>` →
  `verify` → `uninstall` 을 실행한다. frozen `MCPilot0001` SDK 는 번들에 넣지 않는 승인된 별도 런타임 의존성이며
  경로만 `<module dir>/local.json` 에 기록한다. `install`/`uninstall` 은 대상 경로의 모듈 소유권(매니페스트)을 확인한 뒤에만
  동작하며, 비모듈 폴더·경로 오지정은 `MCP_TARGET_NOT_OWNED`/`MCP_TARGET_NOT_DIRECTORY`/`MCP_TARGET_PATH_UNSAFE` 로 거부하고
  무관 파일은 보존한다(업데이트 실패 시 rollback). 관리 경로 구성요소(상위 디렉터리 포함)가 심볼릭 링크이거나 `realpath` 가
  모듈 경계 밖이면 변경 전에 `MCP_TARGET_PATH_UNSAFE` 로 거부하며, rollback 실패 시 백업 디렉터리를 보존하고 non-zero 로 실패한다.
- 탐색 결과가 미설치(`MCP_MODULE_NOT_INSTALLED`) · 매니페스트 손상(`MCP_MODULE_MANIFEST_INVALID`) ·
  파일 손상(`MCP_MODULE_CORRUPT`) · Node 런타임 누락/미달(`MCP_RUNTIME_MISSING`/`MCP_RUNTIME_INCOMPATIBLE`) ·
  frozen SDK 누락/비호환(`MCP_SDK_MISSING`/`MCP_SDK_INCOMPATIBLE`)이면 `mcp_host_call` 이 그 구조화 코드·한국어
  메시지·`details` 를 돌려주고, `McpPanel` 이 `mcp-host-error[data-code]` 로 표시한다(거짓 연결 없음).
- 설치된 번들은 `node <app_data_dir>/mcp-module/host/office-mcp-host.mjs --module-dir <dir>` 로 소스 checkout·tsx
  없이 실행된다. private SDK(frozen `MCPilot0001`) 원본은 복사하지 않는다 — `local.json` 의 `frozenSdkDir` 또는
  `MCPILOT_DIR` 을 쓴다.
- 전체 절차·상태 코드 표·검증(격리 압축해제·node 단독 CLI·실기 Windows/macOS 체크리스트): `docs/engineering-b/r20-install-boundary/README.md`
