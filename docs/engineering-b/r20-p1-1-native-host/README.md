# R2.0 P1-1 — 실제 네이티브 호스트(`__PKPILOT_MCP_HOST__`) 제공자 · host/launcher 조립 (Pickle B)

> **후속(설치 가능한 제품 경계)**: 초설이 delta QA(`#issuecomment-8038242056`)의 P1-1 잔여 지적(환경 변수 필수·선택 모듈
> packaging 없음·기본 탐색 경로 없음)과 최종 잔여 지적(`#issuecomment-8049794871`: 독립 배포 아티팩트·문서·실기 IPC 경로)은
> `feat/r20-fix-b-install-boundary` → `feat/r20-fix-b-dist-artifact` 에서 닫았다 — 선택 모듈 독립 배포 아카이브
> (`hd2lab-office-mcp-module-2.0.0.tar.gz` + `.sha256`, 압축 해제 후 `node cli/office-mcp-module.mjs install|verify|uninstall`),
> 기본 탐색 경로(`<app_data_dir>/mcp-module` → `<resource_dir>/mcp-module`),
> 설치 경계 상태 코드(`MCP_MODULE_NOT_INSTALLED` 등)와 `McpPanel` 표시. 절차·표는
> [`docs/engineering-b/r20-install-boundary/README.md`](../r20-install-boundary/README.md) 참조.
> 아래 문서의 `PKPILOT_MCP_HOST_SCRIPT`·`MCPILOT_DIR` 설명은 **개발/테스트 override** 기준이다.

- 이슈: `HyangDan2/PKPilot0026#86` — Overlord [#issuecomment-8030693799](https://github.com/HyangDan2/PKPilot0026/issues/86#issuecomment-8030693799) 후속(P1-1)
- 기준 exact SHA: **`6afac6e03105ddbb83f445f30e548f06551117b6`** (PR #89 HEAD, `feat/r20-agent-integration`)
- 브랜치: **`feat/r20-fix-b-native-host`** (Draft PR — DO NOT MERGE)
- 병렬: Pickle A(P1-2/P1-3, `feat/r20-fix-a-concurrency` @ `25a03e926905b70b1722b96d0f493cd77b188a97`) / Pickle B(P1-1) 병렬 처리.
  B는 `packages/office-mcp-module`(동시성 파일 `documents.ts`·`path-lock.ts` 등)을 **수정하지 않았다**.
- 상태: **R2.0 P1-1 candidate — Draft PR**. `main`·`beta`·R1.3 Pages·워크플로·태그/Release·frozen `MCPilot0001` core·소비자 레포 불변.

---

## 1. 무엇을 구현했나 (P1-1)

기존 R2.0 B는 `OfficeMcpHostBridge` 계약과 Mock(테스트 더블)만 있었다. 이번 P1-1은 그 계약을 채우는
**실제 호스트 프로세스·실제 MCP 서버 child process·실제 승인 UI·실제 허용 파일 경계**를 기존 Desktop 구조 위에 조립했다.

```
┌────────────────────────────── Workbench (WebView / 정적 빌드) ──────────────────────────────┐
│ McpPanel.tsx  ── 실시간 승인 상자(허용/거절) · 허용 파일 · 도구 호출 · 오류 코드 표시       │
│   └ McpIntegrationController (controller.ts)                                                │
│        └ OfficeMcpHostBridge  ← createNativeHostBridge(transport) (native-bridge.ts)        │
│             ├ Tauri:  invoke('mcp_host_call') + listen('pkpilot-mcp-host-event')            │
│             │          (tauri-host.ts · tauri-bridge.ts 원장 훅)                             │
│             └ 테스트 하네스: window.__PKPILOT_MCP_HOST_TRANSPORT__ (Playwright RPC)          │
└─────────────────────────────────────────────────────────────────────────────────────────────┘
                         │ JSON-line RPC (stdin/stdout) · 이벤트(approval-request …)
┌────────────────────────┴────────────────────────────────────────────────────────────────────┐
│ apps/desktop/src-tauri/src/mcp_host.rs  — 호스트 sidecar spawn · 중계 · WebView emit       │
└────────────────────────┬────────────────────────────────────────────────────────────────────┘
┌────────────────────────┴────────────────────────────────────────────────────────────────────┐
│ apps/desktop/host/office-mcp-host.ts   — 호스트 sidecar(CLI)                               │
│   host-core.ts: 허용 파일 원장(noteOpenedFile/addDocument/removeDocument) · 승인 릴레이     │
│                 모듈 등록/해제·기동/정지 · 연결/해제/재연결 · 취소 · 문서 상태 추적          │
└────────────────────────┬────────────────────────────────────────────────────────────────────┘
                         │ 실제 child process — stdio MCP transport (기본) / loopback+Bearer HTTP(옵션)
┌────────────────────────┴────────────────────────────────────────────────────────────────────┐
│ apps/desktop/host/office-mcp-server-child.ts                                                │
│   → frozen MCPilot0001 Runtime(McpilotRuntime + startStdioTransport/startHttpServer)         │
│   → Pickle A `@pkpilot0026/office-mcp-module` createOfficeMcpModule({ workspaces, approval })│
│      (office@2.0.0 · 124도구 · digest 3e1a1373… 불변)                                       │
└─────────────────────────────────────────────────────────────────────────────────────────────┘
```

### 지원 동작 (P1-1 요구 전부)

| 요구 | 구현 |
| --- | --- |
| 모듈 등록/설치 · 기동/정지 | `registerModule`(실제 MCP 서버 child process 기동 + `tools/list` 124 확인 → `ACTIVE`) · `unregisterModule` → `NOT_REGISTERED` · `start`/`stop`(등록 유지, 서버만 기동/정지 → `DETACHED`) |
| 허용 파일 등록/해제 | 셸 원장(`noteOpenedFile`: 대화상자·드롭·저장으로 쓴 경로+sha256)과 지문이 일치하는 파일만 `addDocument` 허용 → workspace `docN`(루트=파일의 디렉터리, 상대경로=파일명). `removeDocument` 시 서버 재기동. 모든 `office_document_open/create` 호출을 호스트 허용 목록으로 거른다(같은 디렉터리의 형제 파일·`..` 탈출 모두 `PATH_OUTSIDE_WORKSPACE`). |
| 실제 승인 UI 연동 | 모듈 `approval` 훅 → 자식 제어 소켓 → 호스트 → `approval-request` 이벤트 → 패널 승인 상자(`mcp-approval-dialog`: tool/effect/functionId/documentId/path/input) → **허용/거절** → `respondApproval` → 자식 훅 반환. 합성 훅 없음(`OFFICE_MCP_APPROVE` 같은 환경 플래그 미사용). |
| 연결/해제 | `connect`(세대 ↑, `connected`) · `disconnect`(서버 정지, `disconnected`) · `reconnect`(새 MCP 세션 = 새 child process, 세대 ↑) |
| 실행 중 취소 | `cancel`: 진행 중 `tools/call`을 SDK `AbortSignal`로 중단(`notifications/cancelled`)하고 대기 중 승인을 거부 → 결과 `TOOL_CANCELLED`, 문서 무변경. 연결 중 취소도 `cancelled`. |
| 저장/재개방 | 패널의 허용 파일 카드: 열기 · 검증 · 저장(ask 승인) · 닫기 · 재개방. 호스트가 마지막 도구 결과의 `revisionAfter`/`saved.revision`으로 파일별 MCP 문서 상태(documentId·revision·dirty)를 추적한다. |
| 오류 코드 표시 | 도구 결과 `mcp-tool-result[data-code]` + 피드백 `mcp-feedback[data-code]`에 코드 원문·사람용 안내(`MCP_ERROR_HINTS`)·`details` 요약(`describeMcpErrorDetails`)을 표시. `FILE_EXISTS` · `EXTERNAL_MODIFICATION` · `STALE_REVISION` · `APPROVAL_REQUIRED` · `PERMISSION_DENIED` · `PATH_OUTSIDE_WORKSPACE` · `TOOL_CANCELLED` · `DOCUMENT_NOT_ALLOWED` · `SAVE_FAILED` 등. |
| Web 단독 가드 | 호스트 없음 → 기존 `NATIVE_HOST_REQUIRED` 안내·버튼 비활성 그대로. 브라우저 단독 빌드는 어떤 프로세스·서버·파일 접근도 시도하지 않는다(`resolveMcpHostBridge()`가 null). |

### 변경 파일

- Workbench
  - `apps/workbench/src/lib/mcp/contract.ts` — `McpApprovalRequest`/`McpHostEvent`/`McpToolCallResult`/`McpHostServerView`/`McpDocumentState`, `details`, `OfficeMcpHostBridge`에 `start/stop/disconnect/addDocument/removeDocument/callTool/respondApproval/subscribe` 추가, `MCP_ERROR_HINTS`/`describeMcpErrorDetails`.
  - `apps/workbench/src/lib/mcp/host.ts` — 새 브리지 모양 검증, `detectHostTransport`, `resolveMcpHostBridge()`(주입 브리지 → 하네스 transport → Tauri IPC → null).
  - `apps/workbench/src/lib/mcp/native-bridge.ts` (신규) — transport → `OfficeMcpHostBridge`(Tauri·하네스 공용).
  - `apps/workbench/src/lib/mcp/tauri-host.ts` (신규) — Tauri `invoke('mcp_host_call')` · `listen('pkpilot-mcp-host-event')` transport.
  - `apps/workbench/src/lib/mcp/controller.ts` — 기동/정지/연결 해제/허용 파일 해제/도구 호출/승인 결정/문서 바로가기/취소, 승인 대기 목록·마지막 도구 결과 상태.
  - `apps/workbench/src/components/McpPanel.tsx` + `styles/mcp-panel.css` — 비동기 브리지 해석, 모듈/연결/허용 파일/도구 호출/승인 상자/오류 표시 UI.
  - `apps/workbench/src/App.tsx` — XLSX를 세션 생성 전에 열어도 내용 지문(원본 바이트 sha256)을 허용 파일 후보에 싣도록 수정.
  - `apps/workbench/src/lib/platform/tauri-bridge.ts` — 파일 열기/저장 시 호스트 원장(`noteOpenedFile`) 기록(호스트 없으면 조용히 무시).
- Desktop
  - `apps/desktop/host/protocol.ts` · `host-core.ts` · `office-mcp-host.ts` · `office-mcp-server-child.ts` · `tsconfig.json` (신규).
  - `apps/desktop/src-tauri/src/mcp_host.rs` (신규), `src/main.rs`(상태·명령 등록·종료 정리), `Cargo.toml`(`serde`·`serde_json`), `README.md`.
- 검증
  - `apps/workbench/src/lib/__tests__/r20-p1-1-native-bridge.test.ts` (신규 10 tests)
  - `tests/core/r20-p1-1-native-host.test.ts` (신규 4 tests — 실제 child process stdio 통합 + HTTP 두 세션)
  - `tests/e2e/r20-p1-1-native-host.spec.ts` (신규 Playwright 2 tests — 정적 UI → 실제 host bridge → 실제 MCP stdio)
  - `tests/e2e/r20-agent-integration-b.spec.ts` · `apps/workbench/src/lib/__tests__/r20-b-mcp-*.test.ts` — 새 브리지 계약·문구에 맞춰 갱신
  - `docs/engineering-b/r20-p1-1-native-host/tools/native-host-e2e.ts` + `evidence/native-host-e2e-evidence.json` (25 checks)
  - 루트 `package.json` — `typecheck:desktop-host` 추가(체인 포함).

---

## 2. 호스트 RPC 프로토콜 (sidecar JSON-line)

요청(stdin): `{"id":1,"method":"status","params":null}` · 응답(stdout): `{"id":1,"result":…}` 또는 `{"id":1,"error":{code,message,recoverable,documentUnchanged,details?}}`
이벤트(stdout): `{"event":"approval-request|approval-resolved|status","payload":{…}}`

| method | 설명 |
| --- | --- |
| `status` | `{host, module{state,toolCount,registeredAt}, connection{state,generation,lastError}, files[{fileId,fileName,byteLength,revision,originalDigest,workspaceId,path,mcpDocument}], server{state,pid,transport}}` |
| `noteOpenedFile` | 셸 원장 기록 `{path, sha256, fileName, byteLength}` (절대 경로·Office 확장자·64hex만) |
| `addDocument` / `removeDocument` | 허용 파일 등록/해제(원장 지문 일치 필수). workspace 변경 시 서버 재기동·세션 초기화 |
| `registerModule` / `unregisterModule` / `start` / `stop` | 모듈 등록(서버 기동)·해제, 등록 유지 서버 기동/정지 |
| `connect` / `disconnect` / `reconnect` / `cancel` | MCP 세션 연결·해제·재연결(새 세션)·실행 중 취소 |
| `callTool` | `{name, args}` → `{tool, ok, structuredContent, error}` (호스트 허용 목록 게이트 · 승인 대기 · 취소 · 문서 상태 추적) |
| `respondApproval` | `{requestId, decision:'allow'\|'deny'}` → 자식 승인 훅으로 전달 |
| `shutdown` | 호스트 정리(자식 종료·제어 소켓 정리) |

자식 프로세스 제어 소켓(OS 임시 소켓/파이프, 호스트만 사용): `{type:'ready', url?, port?, tools}` · `{type:'approval-request', requestId, request}` ↔ `{type:'approval-response', requestId, decision}`.

호스트 환경(공개 레포에 로컬 경로 없음): `MCPILOT_DIR`(frozen MCPilot0001 체크아웃 — 필수),
`PKPILOT_MCP_TRANSPORT=stdio|http`(기본 stdio), Tauri 쪽은 `PKPILOT_MCP_HOST_NODE`·`PKPILOT_MCP_HOST_SCRIPT`·`PKPILOT_MCP_HOST_ARGS`·`PKPILOT_MCP_HOST_CWD`.

---

## 3. Pickle A PR #90(동시성 교정, `25a03e92`) 오류 코드 정렬

B의 UI·호스트는 A 모듈의 오류 봉투를 **그대로** 옮기며(호스트 `parseToolResult` → 브리지 `hostErrorOf` → 컨트롤러 `McpHostError.details`),
아래 4종 코드와 `details` 필드를 명시적으로 표시한다(`describeMcpErrorDetails`: documentId·expectedRevision·currentRevision·expectedDigest·actualDigest·reason·path·workspaceId).

| 코드 | A 계약 | B 표시/처리 |
| --- | --- | --- |
| `FILE_EXISTS` | `recoverable: true`, `documentUnchanged: true`, `details:{workspaceId,path}` (동시 생성 패자 포함) | 결과 `data-code="FILE_EXISTS"`, 안내 "같은 경로에 파일이 이미 있습니다(동시 생성 충돌 포함) — 덮어쓰지 않았습니다.", `details` 줄 표시. E2E·증빙 확인. |
| `EXTERNAL_MODIFICATION` | `recoverable: false`, `documentUnchanged: true`, `details:{documentId, expectedDigest, actualDigest}`(또는 `reason: path-changed/path-unresolved/file-missing/read-failed`) | `recoverable: false` 줄·`details` 줄 표시, 안내 "…다시 열어 확인하세요(recoverable=false)". E2E·증빙 확인(디스크 바이트 보존 검증). |
| `STALE_REVISION` | `recoverable: true`, `details:{documentId, expectedRevision, currentRevision}` | `details` 줄 표시(expectedRevision/currentRevision). E2E·증빙 확인. |
| `SAVE_FAILED` | `details:{reason:'lock-timeout'}` 등 | 안내 "저장하지 못했습니다 — 원본은 그대로 보존됐습니다(잠금 대기 초과 lock-timeout 등)." `details: reason=…` 표시. 단위 테스트로 표시 형식 확인(실제 lock-timeout 유발은 A 동시성 테스트 소관). |

B는 `packages/office-mcp-module`을 건드리지 않았다 → A `feat/r20-fix-a-concurrency`(25a03e92)와 파일 충돌 없음.
통합(`feat/r20-fix-integration`) 시 추가로 필요한 인터페이스 변경은 없다. A의 오류 봉투(코드·`recoverable`·`details`)가
그대로 `office-mcp-server-child.ts` → host → bridge → UI로 흐른다. B가 쓰는 공개 표면은 A 모듈의
`createOfficeMcpModule({ workspaces, approval })`(기존 그대로)과 `officeToolListJson()`(124·digest 불변)뿐이다.

---

## 4. 검증 (이 컨테이너 · Node v24.11.0 · 2026-12-24 KST)

환경: Linux 컨테이너, Playwright Chromium 1259(`PLAYWRIGHT_BROWSERS_PATH=/workspace/pw-browsers` + 컨테이너 공유 라이브러리 `LD_LIBRARY_PATH`),
frozen `MCPilot0001` 체크아웃 `MCPILOT_DIR=/workspace/work/MCPilot0001`(공개 CI에는 없으므로 해당 테스트는 skip).

### BUILT / TESTED (실행·통과)

| 검사 | 명령 | 결과 |
| --- | --- | --- |
| typecheck(전체 체인) | `npm run typecheck` | **PASS** — packages · node · apps · adapters · cli · mcp · **desktop-host(신규)** |
| build | `npm run build` | **PASS** — `McpPanel` 지연 청크 36.64 kB(구 19.07 kB → 승인 UI·브리지 코드 포함), 초기 JS 696.61 kB |
| Vitest 전체 | `MCPILOT_DIR=… npx vitest run` | **103 files passed / 1 failed**, **1154 tests passed / 1 failed** — 실패 1건은 **기준 SHA(6afac6e)에서도 동일하게 실패**하는 `packages/office-mcp-module/test/mcpilot0001-compat.test.ts` 취소 단언(이 컨테이너의 frozen MCPilot0001 harness 환경 문제, A `mcp-e2e` 기준선도 49/50 동일 실패 — B 변경 무관·A 모듈 무수정) |
| 신규 단위 | `npx vitest run apps/workbench/src/lib/__tests__/r20-p1-1-native-bridge.test.ts` | **10/10 PASS** — 브리지 RPC 매핑·오류 정규화·이벤트·A #90 4종 코드 details·컨트롤러 승인/거절/취소/바로가기·Tauri transport(invoke/listen mock) |
| 신규 통합(실제 프로세스) | `MCPILOT_DIR=… npx vitest run tests/core/r20-p1-1-native-host.test.ts` | **4/4 PASS** — 호스트 코어 규칙 2 + 실제 stdio MCP child 통합 1(등록~재개방·승인 허용/거절·취소·오류 4종·권한 차단·재연결) + HTTP 두 세션 SESSION_MISMATCH 1 |
| 신규 E2E(정적 UI → 실제 host → 실제 MCP stdio) | `npx playwright test tests/e2e/r20-p1-1-native-host.spec.ts --workers=1` | **2/2 PASS** — 아래 시나리오 전부 UI 조작으로 통과 |
| R2.0 B 기존 E2E(회귀) | `npx playwright test tests/e2e/r20-agent-integration-b.spec.ts --workers=1` | **9/9 PASS** — 오프라인 독립 실행 2 · 브라우저 단독 `NATIVE_HOST_REQUIRED` 가드 1 · 가짜 호스트 더블 경로 6 |
| 증빙 E2E 스크립트 | `MCPILOT_DIR=… npx tsx docs/engineering-b/r20-p1-1-native-host/tools/native-host-e2e.ts` | **25/25 PASS** → `evidence/native-host-e2e-evidence.json` |
| 오프라인/경계 정적 테스트 | 위 Vitest 전체에 포함(`tests/core/offline.test.ts` · `wo-r11-b-boundary.test.ts`) | **PASS** — Workbench 소스에 `fetch`/`WebSocket` 등 네트워크 API 0건 유지(하네스 transport 주입은 전역 객체만 사용) |

#### 신규 Playwright E2E (`tests/e2e/r20-p1-1-native-host.spec.ts`) — 정적 UI → 실제 host bridge → 실제 MCP child(stdio)

`page.exposeFunction('__pkpilotHostRpc')` + `addInitScript` 교통로로 **데스크톱과 같은 `createNativeHostBridge`** 를 쓰고,
호스트 CLI를 실제 프로세스로 띄운다. 합성 파일은 `fixtures/xlsx/browser-workbook.xlsx`를 임시 폴더에 복사한 `sample.xlsx`
(같은 폴더에 `sibling.xlsx`도 둠).

1. **전체 시나리오**: 파일 열기 → 패널 호스트 감지 → 켜기 → `현재 문서 허용`(원장 지문 일치) → `모듈 등록`(서버 pid·stdio·124 도구) →
   `연결`(세대 1) → 문서 `열기` → `xlsx_sheet_read`(내용 확인) → `검증` → `xlsx_cell_set` **실제 승인 상자 → 허용**(revision 변경·dirty) →
   다시 편집 → 승인 상자 **거절** → `APPROVAL_REQUIRED`·revision 불변 → `저장`(승인) → 디스크 sha256 변경 확인 →
   `닫기`·`재개방` → 읽기 결과에 편집값 `4242` → `sibling.xlsx`/`../escape.xlsx` → `PATH_OUTSIDE_WORKSPACE`(허용 목록 게이트) →
   `xlsx_sheet_remove` → `PERMISSION_DENIED` → `office_document_create`(same path, 승인 후) → `FILE_EXISTS`(+`details workspaceId=doc1`) →
   stale revision → `STALE_REVISION`(+details, 승인 요청 없음) → 디스크 파일 변조 후 저장 → `EXTERNAL_MODIFICATION`(+details, `recoverable:false`, 디스크 바이트 보존) →
   편집이 승인 대기 중일 때 **취소** → `TOOL_CANCELLED`·revision 불변·승인 상자 닫힘 → `재연결`(세대 2) → 이전 세션 documentId → `DOCUMENT_NOT_FOUND`(새 child process 세션) →
   `정지`/`기동`/`연결`/`연결 해제` → `허용 해제`(목록 비움) → `등록 해제`(`NOT_REGISTERED`, 0 도구). 콘솔·페이지 오류 0.
2. **원장에 없는 파일**: `noteOpenedFile` 없이 연 파일을 `현재 문서 허용` → `DOCUMENT_NOT_ALLOWED` 표시, 허용 목록 비움.

#### 증빙 스크립트 25 checks (`evidence/native-host-e2e-evidence.json`)

호스트 CLI(stdio RPC 경계) 22 + HTTP 모드 3: `host.initial-state` · `allowlist.unopened-file.denied` · `allowlist.add-document` ·
`module.register` · `session.connect` · `document.open` · `document.read` · `approval.request-arrives` · `document.edit.approved` ·
`approval.denied` · `call.cancel` · `document.save` · `document.reopen` · `permission.allowlist-blocked` · `permission.delete-denied` ·
`error.FILE_EXISTS` · `error.STALE_REVISION` · `error.EXTERNAL_MODIFICATION` · `session.reconnect-isolation` · `module.stop-start` ·
`session.disconnect` · `allowlist.remove-unregister` · `http.loopback-running` · `http.unauth-401` · `http.session-separation`(두 번째 실제 MCP 세션 → `SESSION_MISMATCH`).

#### 스크린샷 (`/workspace/downloads/r20_p1_1_*.png`)

- `r20_p1_1_panel_host_detected.png` — 실제 호스트 감지(패널)
- `r20_p1_1_approval_prompt.png` — **실제 승인 상자**(허용 파일 카드 · 도구 호출 · tool/effect/documentId/path/input · 허용/거절)
- `r20_p1_1_tool_result_ok.png` — 편집 승인 후 성공 결과(revisionAfter)
- `r20_p1_1_error_approval_denied.png` — 승인 거절 `APPROVAL_REQUIRED`
- `r20_p1_1_error_path_blocked.png` — 허용 목록 밖 경로 `PATH_OUTSIDE_WORKSPACE`
- `r20_p1_1_error_file_exists.png` — `FILE_EXISTS` (+details)
- `r20_p1_1_error_stale_revision.png` — `STALE_REVISION` (+details)
- `r20_p1_1_error_external_modification.png` — `EXTERNAL_MODIFICATION` (+details, recoverable:false)
- `r20_p1_1_cancel_success.png` — 승인 대기 중 취소 `TOOL_CANCELLED`

---

## 5. NOT RUN (실행·검증하지 못한 것 — 정직 분리)

- **`cargo check` / Tauri Rust 컴파일**: 이 컨테이너에 Rust 툴체인(`cargo`/`rustc`)과 WebKitGTK가 없다 → **NOT RUN**.
  `apps/desktop/src-tauri/src/mcp_host.rs`·`main.rs` 변경과 `Cargo.toml`의 `serde`/`serde_json` 추가는 코드 리뷰 수준까지만 확인.
- **Tauri 패키징·실기 GUI(Windows NSIS/MSI, macOS app/dmg) 및 데스크톱 앱에서 실제 WebView IPC 경로 실행**: **NOT RUN**
  (macOS/Windows 실기 없음). `tauri-host.ts` transport는 단위 테스트에서 `@tauri-apps/api/core`·`event` mock으로 invoke/listen 호출을 확인했고,
  Playwright E2E는 **같은 `createNativeHostBridge` + 같은 호스트·MCP 경로**를 Playwright RPC transport로 실행했다(다른 것은 transport 하나뿐).
- **tauri-bridge.ts `noteOpenedFile` 훅의 실기 실행**: Tauri 런타임에서만 도는 코드 — E2E는 셸 원장 기록을 호스트 RPC로 직접 주입해 검증.
- **`SAVE_FAILED(reason:'lock-timeout')` 실제 유발**: A 동시성 테스트 소관. B는 표시 형식만 단위 테스트로 확인.
- **소비자 레포(`HDAI/HD2AI`, `CHAI/CH2AI`) 실등록/실행** · **실모델(LLM) E2E** · **실제 키/운영 데이터**: **NOT RUN**(불변).
- **frozen `MCPilot0001` core 수정**: 없음(읽기 전용 사용). 이 컨테이너에서 A `mcp-e2e` 기준선 49/50(취소 상태 1건 실패)은 B 변경 전에도 동일했다.

## 6. 알려진 제약

- A 모듈의 workspace 경계는 **디렉터리 루트** 단위다. B 호스트는 허용 파일마다 workspace 를 따로 두고(루트=파일의 디렉터리)
  모든 `office_document_open/create` 호출을 호스트 허용 목록(workspace + 상대경로)으로 거른다. stdio 모드에서는 호스트가 유일한 MCP 클라이언트이므로
  이것이 실효 경계이고, HTTP 모드의 토큰은 호스트만 발급한다(loopback + Bearer, 무인증 401).
- 허용 파일 목록이 바뀌면 모듈 `workspaces` 가 바뀌므로 호스트가 서버 child process 를 재기동하고 연결을 초기화한다(UI 는 상태로 반영).
- `McpPanel` 지연 청크가 19.07 kB → 36.64 kB 로 커졌다(승인 상자·허용 파일 카드·도구 호출·브리지 코드). 초기 번들에는 실리지 않는다.
