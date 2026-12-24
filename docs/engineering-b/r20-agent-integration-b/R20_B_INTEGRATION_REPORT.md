# R2.0 Pickle B — Integration + Workbench/Desktop Report (Candidate)

- Issue: `HyangDan2/PKPilot0026#86` — `WO-PK0026-R20-0001-REV00 — Office MCP Module / Agent Integration`
- Role: **Pickle B** — Integration + Workbench/Desktop
- Branch: `feat/r20-agent-integration-b`
- Base: `0dcfe41b7988d103f5c2c659e2641f512c54e936` (R1.3 FINAL delta B, 불변)
- 구현 커밋: `a9d7cbeaef1e24a253aa3bc5640343beabff5ea2`
- 상태: **R2.0 candidate — Draft PR (DO NOT MERGE)**. `main`·`beta`·기존 Pages·태그·Release 불변.
- 상대 트랙: Pickle A `feat/r20-agent-integration-a`(Core + MCP Module) — 이 보고서 작성 시점까지 A 확정 계약이
  아직 공유되지 않아, B는 **A 계약이 갈아 끼워지는 지점을 얇은 인터페이스로 고정**하고 후보 구현을 얹었다.

---

## 1. 무엇을 만들었나 (B 범위)

기존 R1.3 Workbench/Desktop 과 Web static build를 **그대로 둔 채** 선택 모듈 MCP 연동을 위한 최소 UI·경계만 얹었다.

| 항목 | 결과 |
| --- | --- |
| 선택적 MCP 설정 패널 | 헤더 `⋯ 더보기` 메뉴 → **MCP 연동…**(`mcp-settings-open`) → 다이얼로그(`mcp-panel`) |
| 켜기/끄기 | `mcp-toggle`(role switch, `aria-checked`) — **기본 꺼짐**, `localStorage` 키 `pkpilot0026.mcp.enabled` |
| 모듈 등록/상태/해제 | `mcp-register` · `mcp-refresh` · `mcp-unregister`, 상태 `mcp-module-state[data-state]` (MCPilot0001 `ModuleState` 철자: `NOT_REGISTERED`…`ACTIVE`…`REJECTED`), 도구 수 `mcp-module-toolcount` |
| 연결/재연결/취소 | `mcp-connect` · `mcp-reconnect` · `mcp-cancel`, 상태 `mcp-connection-state[data-state]` (`disconnected/connecting/connected/reconnecting/cancelled/error`), 세대 `mcp-connection-generation` |
| 오류·취소 피드백 | `mcp-feedback[data-kind][data-code]`(info/ok/warn/error + 호스트 코드) · `mcp-connection-error`(호스트 오류 코드·메시지 원문) |
| manifest capability · 권한 요약 | `mcp-tool-count`(118) · `mcp-format-counts`(xlsx 25 · pptx 51 · docx 42) · `mcp-perm-allow/ask/deny`(25 / 83 / 10) · 도구별 `mcp-tool-<name>[data-permission][data-function-id]` |
| 세션 파일 등록(호스트 게이트) | `mcp-current-file` · `mcp-register-file` · `mcp-file-list` — 현재 열린 문서 정보(`documentId`, `fileName`, `byteLength`, `revision`, `digest`)만 넘김(파일 경로·문서 바이트 미전달) |
| 브라우저 단독 가드 | 호스트 브리지가 없으면 `mcp-native-only-note`만 표시, 등록·해제·연결·재연결·취소·파일 등록 **모두 비활성**. 켜면 `NATIVE_HOST_REQUIRED` 경고만 남고 아무 실행도 시도하지 않는다 |
| 지연 로딩 | 패널(`McpPanel` chunk 18,662 B + CSS 2,607 B)과 manifest/`@pkpilot0026/mcp-adapter`는 **패널을 열 때만** 로드 |
| 초기 번들 영향 | `index` 784,043 B → 785,960 B (**+1.92 kB raw**), `index.css` 54,343 B **동일** |

### 바뀐 파일

| 파일 | 내용 |
| --- | --- |
| `apps/workbench/src/lib/mcp/contract.ts` (신규) | B 후보 계약 타입: `McpPermission` · `McpModuleState` · `McpConnectionPhase` · `McpToolSummary` · `McpManifestSummary` · `McpHostStatus` · `McpRegisterFileRequest` · **`OfficeMcpHostBridge`** |
| `apps/workbench/src/lib/mcp/permission.ts` (신규) | 후보 권한 정책 `evaluateToolPermission` / `summarizePermissions` (오버라이드 지원) |
| `apps/workbench/src/lib/mcp/manifest.ts` (신규) | `adapters/mcp`의 `createAgentTools`·`toolListJson` 재사용 → `loadOfficeMcpManifest()` |
| `apps/workbench/src/lib/mcp/host.ts` (신규) | `detectMcpHostBridge()` — `window.__PKPILOT_MCP_HOST__` 모양 검증 후 반환, 없으면 `null` |
| `apps/workbench/src/lib/mcp/controller.ts` (신규) | React 비의존 상태 컨트롤러 `McpIntegrationController` (켜기/끄기·등록·해제·연결·재연결·취소·파일 등록 + 가드) |
| `apps/workbench/src/components/McpPanel.tsx` (신규) | 패널 UI(지연 청크), manifest 요약 로딩 |
| `apps/workbench/src/styles/mcp-panel.css` (신규) | 패널 전용 CSS(패널과 함께 지연 로딩) — 토큰만 사용, R1.3 스타일 변화 없음 |
| `apps/workbench/src/components/Header.tsx` | `onOpenMcp?` prop + 더보기 메뉴 아래 구분선·`MCP 연동…` 항목(1행 아이콘 툴바 불변) |
| `apps/workbench/src/components/Icon.tsx` | `plug` 아이콘 추가 |
| `apps/workbench/src/App.tsx` | `mcpOpen` 상태, `McpPanel` lazy+Suspense, `mcpCurrentFile`(현재 문서 정보) |
| `apps/workbench/src/lib/office.ts` | `loadOfficeFunctionManifests()` 추가 — **엔진 경계는 이 파일 하나**(D-1 허용 목록 유지) |
| `apps/workbench/tsconfig.json` · `apps/workbench/vite.config.ts` · `vitest.config.ts` | `@pkpilot0026/mcp-adapter` 별칭 추가 |
| `apps/workbench/src/lib/__tests__/r20-b-mcp-*.test.ts` (신규 4파일) | 정책·컨트롤러·호스트 감지·manifest 요약 단위 테스트 29건 |
| `tests/e2e/r20-agent-integration-b.spec.ts` (신규) | 오프라인 독립 실행 · 브라우저 단독 가드 · 호스트 더블 경로 E2E 9건 |
| `docs/engineering-b/r20-agent-integration-b/**` (신규) | 이 보고서 · 설치/연결 안내 · 소비자 레포 설정 예시 |

---

## 2. 설계 요약

### 2.1 실행 경계 — 브라우저 단독 vs 네이티브 호스트

```
[Workbench UI: McpPanel]
        │  (McpIntegrationController — 상태 머신·가드·피드백)
        ▼
[OfficeMcpHostBridge | null]   ← detectMcpHostBridge(): window.__PKPILOT_MCP_HOST__
        │  없음 → 브라우저 단독: 안내만, 모든 동작 비활성/NATIVE_HOST_REQUIRED
        ▼
네이티브 호스트(데스크톱 셸/승인된 host) — stdio/Streamable HTTP transport·MCPilot0001 모듈 실행 (A 확정 계약)
```

- Workbench 코드에는 **셸 실행·로컬 서버 탐색·임의 포트 접속·네트워크 호출이 없다** (`tests/core/offline.test.ts`의 금지 패턴 0건 유지).
- 호스트 브리지는 **주입된 객체 하나**(`kind: 'native'`)로만 접촉한다. 모양이 어긋나면 무시한다(`r20-b-mcp-host.test.ts`).
- 브리지 메서드(후보): `status` · `registerModule` · `unregisterModule` · `connect` · `reconnect` · `cancel` · `registerFile`.
  모두 `McpHostStatus` 스냅샷을 돌려주고, 실패는 `{ code, message }`를 가진 오류로 던진다.

### 2.2 manifest·권한 요약 (재사용, 중복 없음)

- 도구 목록은 `adapters/mcp`의 **`createAgentTools`·`toolListJson`을 그대로 호출**해 만든다(도구 정의를 손으로 쓰지 않음).
  포맷 manifest(`XLSX_MANIFEST` · `PPTX_MANIFEST` · `DOCX_MANIFEST`)는 엔진 경계 파일 `office.ts`의
  `loadOfficeFunctionManifests()`를 통해서만 읽는다(D-1 경계 검사: Workbench는 pptx/docx를 직접 import하지 않는다).
- 결과: R1.3 계약 `1.3.0` **118함수**(xlsx 25 / pptx 51 / docx 42), digest는 `toolListJson(manifests).digest`와 일치.
  모듈 생명주기 도구(open/create/save/close/status)는 A 모듈 몫이라 이 요약에 섞지 않는다.
- **도구 이름 투영(Alignment with A, 코멘트 8027850871)**: `functionId`의 `.` → `_` 단일 기계적 투영
  (`pptx.text.set` → `pptx_text_set`, `projectOfficeToolName`). 118개 이름이 1:1·충돌 0이며 동결 SDK의
  이름 규칙 `^[a-zA-Z0-9_-]{1,64}$`를 통과한다(`r20-b-mcp-manifest.test.ts`). 원본 `functionId`는 요약 데이터와
  `data-function-id`·행 `title`에 그대로 보존한다. A 확정 매핑이 오면 이 함수 1곳만 교체한다.
- **후보 권한 정책**(`permission.ts`, A 예상 계약의 allow/ask/deny 목록과 정렬):
  - `delete*` / `remove*` 동사 → **deny** (10개: xlsx 3 · pptx 3 · docx 4)
  - 어댑터 `annotations.destructive === false` 또는 읽기 동사(`inspect/list/find/capability/status/state/check/read/inventory`) → **allow** (25개)
  - 그 밖의 문서 변경 → **ask** (83개)
  - 호스트/계약이 `McpPermissionOverrides`(`{ [functionId]: 'allow'|'ask'|'deny' }`)를 주면 그 값이 기본 판정을 이긴다.
- 패널은 각 권한의 근거 문구(`permissionReason`)를 도구 행의 `title`로 그대로 노출한다(숨은 정책 없음).

### 2.3 A 확정 계약이 갈아 끼워지는 지점 (통합 시 최소 diff)

| A 계약 항목 | B의 현재 후보 | 교체 지점 |
| --- | --- | --- |
| 도구 이름 규칙 | A 예상 계약 반영: `functionId`의 `.` → `_` 기계적 투영(`pptx_text_replace`) + 원본 `functionId` 보존 | `manifest.ts` `projectOfficeToolName` 1곳 |
| 권한 정책 | 후보 정책(§2.2, A 예상 목록 정렬) | `permission.ts` `evaluateToolPermission` (또는 호스트 `overrides` 주입) |
| 모듈 id·버전·manifest | `office-standalone` · `0.1.0-r2.0-candidate` | `contract.ts` 상수 3개 |
| host 상태/명령 모양 | `McpHostStatus` · `OfficeMcpHostBridge` | `contract.ts` 타입 + `host.ts` 어댑터 |
| file/session 요청 | `{ documentId, fileName, byteLength, revision, digest }` (바이트 미전송) | `McpRegisterFileRequest` |
| stdio/HTTP transport·SDK 실행·생명주기 도구 | **없음(호스트·A 모듈 몫)** | 호스트 브리지 구현 |

> **A 예상 계약 코멘트(8027850871) · Acting PO 정렬 코멘트(8028166113) 반영 사항**
> - 도구 이름: 단일 기계적 투영·1:1 역매핑·충돌 0·원본 ID 보존 — 반영됨(테스트로 고정).
> - 권한: `inventory`·`render.inspect` 포함 조회·검증 allow, mutation ask, 삭제·외부 전송·미등록 deny — 후보 정책에 반영됨.
>   승인 거부/승인 요청의 실제 실행 전 차단은 A 모듈·host approval hook 몫이며, B UI는 호스트가 돌려준 상태·오류를 그대로 표시한다.
> - 데이터 경계: 평상시 read/edit/validate/save는 documentId/ref·변경 내역·revision/digest 참조만 — B는 파일 등록 요청에
>   **문서 바이트를 보내지 않는다**(경로·bytesBase64 미전달). 명시적 export/handoff는 A 계약 범위.
> - 새로운 실행 차단 규칙·에이전트 오케스트레이션은 만들지 않았다(선택 모듈 UI·호스트 브리지 경계와 피드백만).

---

## 3. 검증 (이 실행 환경에서 실제로 돌린 것)

환경: Node v24.11.0, npm 11.6.1, Playwright Chromium headless shell 1259(로컬 라이브러리 경로 사용), 2026-12-24 KST.
E2E는 이 환경의 공유 메모리 제약(`/dev/shm` 64M)으로 병렬 worker에서 Chromium `Target crashed`가 나므로
**`--workers=1`**로 실행했다(CI 설정과 동일하게 `CI=1`→workers 1).

| 검사 | 명령 | 결과 |
| --- | --- | --- |
| typecheck | `npm run typecheck` | PASS (packages · node · apps · adapters · cli) |
| build | `npm run build` | PASS — `index` 785,960 B(gzip 238.03 kB) / `McpPanel` 18,662 B + CSS 2,607 B / `index.css` 54,343 B(기준과 동일) |
| Vitest 전체 | `npx vitest run` | **100 files / 1,126 tests PASS** (기준 96/1,097 + 신규 4/29) |
| 신규 E2E | `npx playwright test tests/e2e/r20-agent-integration-b.spec.ts --workers=1` | **9/9 PASS** |
| 회귀 E2E (영향 범위) | 아래 목록 `--workers=1` | **253 PASS** (아래 참고) |
| 경계·오프라인 정적 검사 | `tests/core/wo-r11-b-boundary.test.ts` · `tests/core/offline.test.ts` | PASS (Workbench의 pptx/docx 직접 import 0건 유지 · 네트워크 API 0건) |

### 신규 E2E 9건 (`tests/e2e/r20-agent-integration-b.spec.ts`)

1. MCP 없이 열고 편집하고 저장·재개방 — 외부 네트워크 요청 **0건**, 기본 꺼짐 상태 확인 (R1.3 독립 실행 회귀)
2. 헤더 더보기 메뉴에 MCP 항목이 생겨도 1행 아이콘 툴바 유지
3. 브라우저 단독 가드 — 켜면 `NATIVE_HOST_REQUIRED` 안내만, 등록·연결·파일 등록 비활성, 새로 열어도 동일
4. manifest/권한 요약 — 브라우저 단독에서도 118 · 25/51/42 · allow 25 / ask 83 / deny 10, 투영 이름(`pptx_slide_inspect` · `data-function-id="pptx.slide.inspect"`)과 대표 도구 권한
5. 호스트(테스트 더블) — 켜기 → 등록(`ACTIVE`, 118) → 새로고침 → 연결(세대 1) → 재연결(세대 2) → 파일 등록(`file:1`) → 해제(`NOT_REGISTERED`, 0). 호출 순서 `status, registerModule, status, connect, reconnect, registerFile, unregisterModule`
6. 연결 대기 중 취소 → `cancelled`, 다시 조작 가능 (`status, connect, cancel`)
7. 호스트 오류 → `connection.state=error`, `SESSION_EXPIRED` 코드·메시지 원문, 재시도 가능
8. 모듈 등록 거부(`REJECTED`)는 성공으로 표시하지 않음(warn/REJECTED, 도구 0)
9. 문서를 닫으면 세션 파일 등록 버튼 비활성

> 4~9는 `page.addInitScript`로 주입한 **테스트 더블**(`__PKPILOT_MCP_HOST__`, 실제 transport·MCP 서버 실행 없음)로
> UI·컨트롤러의 실제 경로를 검증한 것이다. 실제 네이티브 호스트·MCP 실행은 아래 NOT RUN이다.

### 회귀 E2E (기준선 대비, `--workers=1`)

| 파일 | 통과 |
| --- | --- |
| `wo-ui-0001-p1.spec.ts` (일반 모드 금지 문구·더보기 메뉴·12조합) | 23 |
| `wo-r10-hotfix-b.spec.ts` · `wo-r10-hotfix-b-rc4-mode.spec.ts` · `r13-final-b-ui.spec.ts` (1행 툴바 포함) | 25 |
| `r13-g2-integration.spec.ts` · `r12-b-preview-roundtrip.spec.ts` · `wo-r11-b-indep.spec.ts` · `workbench.spec.ts` | 27 |
| `workbench-b2` · `workbench-b3` · `workbench-office` · `workbench-xlsx` · `wo-0005b-desktop-adapter` | 45 |
| `wo-r11-b-inline-format-preservation` · `wo-r11-b-pptx-paragraph-split-merge` · `wo-r11-b-ui-direct-edit` · `wo-r12-b-m8-ui-e2e` · `wo-ui-0001-p0` · `r12-b-h-ui-integration` · `r13-b-ui` · `r13-delta-b-ui` | 58 |
| `wo-0004b-perf` · `wo-0004b-real-files` · `wo-0004b-responsive` · `wo-0004b-security` | 75 PASS / 1 FAIL(타이밍 비교 `worker=off` 프레임 공백 비교 — **단독 재실행 4/4 PASS**, 환경 타이밍 플레이크) |
| `r12-perf.spec.ts` | 9 skipped (기본 skip 설정) |

### 스크린샷 (`/workspace/downloads/`)

- `r20_b_standalone_workbench_unchanged.png` — MCP 꺼짐 상태 독립 Workbench(1행 아이콘 툴바 그대로, 편집 후)
- `r20_b_mcp_panel_browser_only.png` — 브라우저 단독: 켰지만 네이티브 호스트 전용 안내·버튼 비활성·manifest 요약
- `r20_b_mcp_panel_host_connected.png` — 호스트 더블: 모듈 `ACTIVE` 118 · 연결(세대 2) · 파일 `file:1` 등록

---

## 4. NOT RUN (실행·검증하지 않은 것)

- **Pickle A `feat/r20-agent-integration-a` 통합**: A 확정 manifest/이름·권한 정책·file/session 계약·Office Module 패키지가 아직
  공유되지 않아 실제 모듈과의 정합·실행 검증은 하지 않았다(B는 후보 경계만 고정).
- **실제 MCP transport / MCPilot0001 플랫폼 E2E**: stdio/Streamable HTTP 연결, `initialize → tools/list → tools/call`,
  실제 Office 문서 생성·편집·저장/재개방은 실행하지 않았다(A 범위·호스트 구현 필요).
- **소비자 레포 `HDAI/HD2AI`, `CHAI/CH2AI`**: 접근·수정·실제 등록/발견/실행 모두 **NOT RUN**(설정 예시는 합성 placeholder).
  접근 권한·레포 PO 승인 필요.
- **Desktop GUI 설치/실행(Tauri 빌드·실기기)**: 네이티브 호스트 브리지 구현과 함께 별도 단계. Windows/macOS 실기 GUI NOT RUN.
- **실제 네이티브 호스트 브리지 구현**: 데스크톱 셸이 `__PKPILOT_MCP_HOST__`를 주입하는 코드(Rust/sidecar)는 이번 B 범위에
  포함하지 않았다 — UI가 기대는 브리지 계약과 감지만 있고, E2E는 테스트 더블로 검증했다.
- **독립 QA(Duet/Futaba)**: 통합 후보 제출 후 수행.
- **`r12-perf.spec.ts`**: 기본 skip.

---

## 5. 다음 단계 (통합 대기)

1. A가 `#86`에 확정 계약(도구 이름 매핑·권한 정책·file/session·host 브리지/모듈 manifest)을 올리면 §2.3 표의 지점만 교체·정렬.
2. 통합 후보에서 A 모듈 + 호스트 브리지로 실제 stdio MCP client `initialize → tools/list → tools/call → save/reopen` 확인.
3. 소비자 레포 PO 승인 후 `client-config-examples`를 실제 등록 예시로 교체·E2E.
4. Draft PR → Futaba 독립 QA → Acting PO engineering acceptance. (main 병합·릴리스·Pages 교체는 별도 승인)
