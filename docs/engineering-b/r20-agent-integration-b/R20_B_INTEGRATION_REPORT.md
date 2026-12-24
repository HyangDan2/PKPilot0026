# R2.0 Pickle B — Integration + Workbench/Desktop Report (A+B 통합 후보)

- Issue: `HyangDan2/PKPilot0026#86` — `WO-PK0026-R20-0001-REV00 — Office MCP Module / Agent Integration`
- Role: **Pickle B** — Integration + Workbench/Desktop
- Branch: **`feat/r20-agent-integration`** (A+B 통합 후보, base `beta` Draft PR — **DO NOT MERGE**)
  - base: `0dcfe41b7988d103f5c2c659e2641f512c54e936` (R1.3 FINAL delta B, 불변)
  - A: `feat/r20-agent-integration-a` `f1e0f7a3471aa0d3de4156aaec81daf1cbfffc39` (Draft PR #87, untouched)
  - B: `feat/r20-agent-integration-b` `1c87e51004e6e89fad687742c84a154c74297cab` (Draft PR #88, untouched)
  - 통합 merge `f15c76aa773accd129ea4b93330b28464ba563f8` + A 계약 정렬 커밋(이 브랜치 HEAD)
- 상태: **R2.0 candidate — Draft PR**. `main`·`beta`·기존 Pages·태그·Release·워크플로·MCPilot0001 core·소비자 레포 불변.
- A 확정 계약: `docs/engineering-a/wo-r20-a/CONTRACT.md` · `CLIENT_CONNECTION_GUIDE.md` · `@pkpilot0026/office-mcp-module` (`office@2.0.0`)

---

## 1. A 계약과의 정렬 (이번 통합 커밋의 핵심)

| 항목 | A 확정 계약 | B 통합 후보 반영 |
| --- | --- | --- |
| 도구 정본 | `@pkpilot0026/office-mcp-module` `registry.ts` · `officeToolListJson()` — **124도구**(엔진 118 + 생명주기 6) · digest `3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a` | 패널 manifest 요약이 **A 레지스트리 결과를 그대로** 읽음(`@pkpilot0026/office-mcp-module/registry` 동적 import — 브라우저 안전한 `registry.ts`만; `node:fs` 쓰는 `index.ts`·`documents.ts`는 미사용). 자체 도구 정의·분류 없음 |
| 도구 이름 | `functionId.replaceAll('.', '_')` 단일 기계적 투영 + 원본 `functionId` 보존 | 그대로 표시(투영 이름 `data-testid`, 원본 `data-function-id`·행 title). 생명주기 6도구 `functionId: null`, `kind: 'lifecycle'`, `format: 'all'` |
| 모듈 id·버전 | `office` · `Office Standalone` · `2.0.0` · 도구 manifest `1.0.0` | `contract.ts` 상수 = 레지스트리 상수(테스트로 대조). 컨트롤러 초기 모듈 뷰가 `office@2.0.0` |
| 권한 정책 | `policy.ts` 단일 정본 — read/validate/session → `allow`(31) · mutation/create → `ask`(82) · delete → `deny`(11) · external-send/미등록 → `deny` | B의 자체 휴리스틱 제거 — 레지스트리 `effect`·`defaultPermission`을 그대로 쓰고, 호스트 재정의(`permissions: { [toolName]: … }`)만 덮어씀. 분포 31/82/11 · 효과 29/1/79/3/11/1 일치 |
| 오류 봉투 | `isError:true` + JSON `{ status:'error', code, message, recoverable, documentUnchanged, details? }` | 호스트 브리지 오류 `McpHostError`에 `recoverable?`·`documentUnchanged?` 수용, 패널은 코드·메시지(+`문서 무변경`) 그대로 표시 |
| 파일·세션 | host 등록 `workspaces:[{id,root}]`, `documentId`, `revision`(`sha256:<12hex>:<len>`), `originalDigest`, `save`(원자적)·재개방 | 파일 등록 요청 후보를 `{ documentId, fileName, byteLength, revision, originalDigest }`로 정렬 — 경로·문서 바이트 미전달. 실제 open/save는 host·A 모듈(`office_document_*`) 몫 |
| 실행·transport | `createOfficeMcpModule({ workspaces, approval, permissions? })` → `MCPilot0001` Runtime · stdio(`office-mcp-stdio-server.ts`) / loopback+Bearer HTTP(`office-mcp-http-server.ts`) | 브라우저 단독 빌드는 모듈·서버를 띄우지 않는다 — `window.__PKPILOT_MCP_HOST__`를 주입하는 **Native host(Desktop/Server)만**. 패널은 등록/상태/해제·연결/재연결/취소·오류만 보여 줌 |
| 승인 훅 | `approval(request)`가 `true`일 때만 ask 실행, 없으면 `APPROVAL_REQUIRED` | B UI는 승인 정책을 직접 만들지 않는다(호스트 소유). 호스트가 돌려준 상태·오류를 표시 |

## 2. B 범위 UI·경계 (변경 없음 — A 계약에 맞춰 값·타입만 정렬)

- 헤더 `⋯ 더보기` → **MCP 연동…**(`mcp-settings-open`) → `mcp-panel`(지연 로딩). 기본 **꺼짐**(`localStorage pkpilot0026.mcp.enabled`).
- 켜기/끄기(`mcp-toggle`), 모듈 등록/상태/해제(`mcp-register`·`mcp-refresh`·`mcp-unregister`, `mcp-module-state[data-state]`, `mcp-module-toolcount`), 연결/재연결/취소(`mcp-connect`·`mcp-reconnect`·`mcp-cancel`, `mcp-connection-state`, `mcp-connection-generation`, `mcp-connection-error`), 세션 파일 등록(`mcp-current-file`·`mcp-register-file`·`mcp-file-list`), 피드백(`mcp-feedback[data-kind][data-code]`).
- manifest·권한 요약: `mcp-tool-count` **124** · `mcp-engine-count` 118 · `mcp-lifecycle-count` 6 · `mcp-format-counts` (`xlsx 25 · pptx 51 · docx 42 · 생명주기 6`) · `mcp-perm-allow/ask/deny` **31 / 82 / 11** · `mcp-tool-<projected>[data-permission][data-effect][data-kind][data-function-id]` · 정책 메모 `mcp-policy-note`(모듈 `office@2.0.0` · 도구 manifest `1.0.0` · 계약 `1.3.0` · digest `3e1a1373ac237578…`).
- **브라우저 단독 가드**: `__PKPILOT_MCP_HOST__`가 없으면 `mcp-native-only-note`만 표시, 모든 동작 버튼 비활성 + `NATIVE_HOST_REQUIRED`. 셸·로컬 서버·임시 파일 실행 시도 없음(`tests/core/offline.test.ts` 0건 유지).
- R1.3 불변: 1행 아이콘 툴바·레이아웃 그대로. `index.css` 54,343 B 동일. 초기 JS(정적 closure) 785,111 B = 기준 784,043 B 대비 **+1.07 kB**. 패널은 지연 청크: `McpPanel` 19,070 B + CSS 2,607 B + `registry` 22,381 B(패널 열 때만).

### 통합 후 바뀐 B 파일 (A 대비)

- `apps/workbench/src/lib/mcp/contract.ts` — A `OfficeEffect`/`OfficePermission` 타입 재사용, 모듈 상수 `office@2.0.0`, 도구 요약에 `kind`·`effect`·`functionId(null 허용)`·`format('all')`, 오류 `recoverable/documentUnchanged`, 파일 요청 `revision`·`originalDigest`.
- `apps/workbench/src/lib/mcp/permission.ts` — 자체 분류 제거, A 레지스트리 `defaultPermission` + 호스트 `overrides`(도구 이름 키)만 적용.
- `apps/workbench/src/lib/mcp/manifest.ts` — `@pkpilot0026/office-mcp-module/registry`의 `officeToolListJson()` 정본 소비(124도구·digest 그대로).
- `apps/workbench/src/lib/mcp/controller.ts` — 초기 모듈 뷰 `office@2.0.0`, 오류 봉투 필드 수용.
- `apps/workbench/src/components/McpPanel.tsx` — 124/118/6·31/82/11 표시, `data-effect`·`data-kind`, 정렬 칩 `A 계약 정렬 · office@2.0.0`.
- `apps/workbench/src/App.tsx` — 파일 등록 후보 `originalDigest`(문서 identity contentHash) 정렬.
- `apps/workbench/src/lib/office.ts` — B-only에 있던 `loadOfficeFunctionManifests` 제거(이제 A 레지스트리가 manifest를 소유).
- `apps/workbench/tsconfig.json` · `apps/workbench/vite.config.ts` · `vitest.config.ts` — `@pkpilot0026/office-mcp-module/{registry,types}`·`@pkpilot0026/mcp-adapter` 별칭(vitest는 A alias와 병합).
- 테스트: `apps/workbench/src/lib/__tests__/r20-b-mcp-{permission,manifest,controller,host}.test.ts` — A 정본 값(124·digest·31/82/11·상수 일치·생명주기 6) 검증으로 갱신. `tests/e2e/r20-agent-integration-b.spec.ts` — 124/31/82/11·생명주기 도구 행·`data-effect` 검증으로 갱신.
- 문서: `docs/engineering-b/r20-agent-integration-b/**`(이 보고서 · 설치/연결 안내 · `client-config-examples` A 계약 형식으로 정렬).

## 3. 검증 (이 실행 환경, 2026-12-24 KST · Node v24.11.0 · Playwright Chromium 1259 · E2E `--workers=1`)

| 검사 | 명령 | 결과 |
| --- | --- | --- |
| typecheck(전체) | `npm run typecheck` | PASS — packages · node · apps · adapters · cli · **mcp(A 모듈 포함)** |
| build | `npm run build` | PASS — 초기 JS closure 785,111 B(기준 대비 +1.07 kB), `McpPanel` 19,070 B + CSS 2,607 B + `registry` 22,381 B 지연 |
| Vitest 전체 | `npx vitest run` | **101 files passed + 1 skipped** / **1,140 tests passed + 1 skipped** (skip = A의 `mcpilot0001-compat` — `MCPILOT_DIR` 미설정 시 skip, A 설계대로) |
| 신규 E2E | `npx playwright test tests/e2e/r20-agent-integration-b.spec.ts --workers=1` | **9/9 PASS** |
| 회귀 E2E(영향 범위) | 아래 목록 `--workers=1` | **254 PASS** |
| 정적 경계/오프라인 | `wo-r11-b-boundary` · `offline` (vitest 포함) | PASS — Workbench의 pptx/docx 직접 import 0건, 네트워크 API 0건 |

### 신규 E2E 9건 (`tests/e2e/r20-agent-integration-b.spec.ts`)

1. MCP 없이 열고 편집하고 저장·재개방 — 외부 네트워크 요청 **0건**, 기본 꺼짐 확인(R1.3 독립 실행 회귀)
2. 헤더 더보기 메뉴에 MCP 항목이 생겨도 1행 아이콘 툴바 유지
3. 브라우저 단독 가드 — 켜면 `NATIVE_HOST_REQUIRED` 안내만, 등록·연결·파일 등록 비활성, 새로 열어도 동일
4. manifest/권한 — A 정본 124 = 엔진 118 + 생명주기 6 · xlsx 25/pptx 51/docx 42 · allow 31/ask 82/deny 11 · `pptx_slide_inspect`(read/allow, `data-function-id="pptx.slide.inspect"`) · `pptx_text_replace`(ask) · `pptx_slide_delete`(delete/deny) · `office_document_open`(lifecycle/allow, functionId `''`), `office_document_save`(ask), `office_document_validate`(allow) · 정책 메모 `office-mcp-module registry · office@2.0.0 · digest 3e1a1373ac237578…`
5. 호스트(테스트 더블) — 켜기 → 등록(`ACTIVE`, 124) → 새로고침 → 연결(세대 1) → 재연결(세대 2) → 파일 등록(`file:1`) → 해제(`NOT_REGISTERED`, 0). 호출 순서 `status, registerModule, status, connect, reconnect, registerFile, unregisterModule`
6. 연결 대기 중 취소 → `cancelled`, 다시 조작 가능 (`status, connect, cancel`)
7. 호스트 오류 → `connection.state=error`, `SESSION_EXPIRED` 코드·메시지 원문, 재시도 가능
8. 모듈 등록 거부(`REJECTED`)는 성공으로 표시하지 않음(warn/REJECTED, 도구 0)
9. 문서를 닫으면 세션 파일 등록 버튼 비활성

> 4~9는 `page.addInitScript`로 주입한 **테스트 더블**(`__PKPILOT_MCP_HOST__`, 실제 transport·MCP 서버 실행 없음)로
> UI·컨트롤러의 실제 경로를 검증한 것이다. 실제 호스트·MCP 실행은 아래 NOT RUN이다.

### 회귀 E2E (`--workers=1`)

| 파일 | 통과 |
| --- | --- |
| `wo-ui-0001-p1` 23 · `r13-final-b-ui` 8 · `wo-r10-hotfix-b` · `wo-r10-hotfix-b-rc4-mode` | 48 |
| `r13-g2-integration` · `r12-b-preview-roundtrip` · `wo-r11-b-indep` · `workbench` · `workbench-b2/b3/office/xlsx` · `wo-0005b-desktop-adapter` | 72 |
| `wo-r11-b-inline-format-preservation` · `wo-r11-b-pptx-paragraph-split-merge` · `wo-r11-b-ui-direct-edit` · `wo-r12-b-m8-ui-e2e` · `wo-ui-0001-p0` · `r12-b-h-ui-integration` · `r13-b-ui` · `r13-delta-b-ui` | 58 |
| `wo-0004b-real-files` · `wo-0004b-responsive` · `wo-0004b-security` | 72 |
| `wo-0004b-perf` | 4/4 PASS (별도 실행) |
| `r12-perf.spec.ts` | 9 skipped (기본 skip) |

### 스크린샷 (`/workspace/downloads/`)

- `r20_b_standalone_workbench_unchanged.png` — MCP 꺼짐 상태 독립 Workbench(1행 아이콘 툴바 그대로, 편집 후)
- `r20_b_mcp_panel_browser_only.png` — 브라우저 단독: 네이티브 호스트 전용 안내·버튼 비활성·A 정본 manifest 요약
- `r20_b_mcp_panel_host_connected.png` — 호스트 더블: 모듈 `ACTIVE` 124 · 연결(세대 2) · `file:1` 등록 · `office@2.0.0`

---

## 4. NOT RUN (실행·검증하지 않은 것)

- **실제 네이티브 호스트 브리지 구현**: 데스크톱 셸/호스트가 `createOfficeMcpModule`로 모듈을 조립하고 `MCPilot0001` Runtime(stdio 또는 loopback+Bearer HTTP)을 띄워 `__PKPILOT_MCP_HOST__`를 주입하는 코드는 이번 B 범위에 없다 — E2E는 테스트 더블로 검증했다.
- **Desktop GUI 설치/실행(Tauri 빌드·실기기)** — Windows/macOS 실기 GUI NOT RUN.
- **실제 MCP transport / MCPilot0001 플랫폼 E2E**(B 경로): A의 E2E(공식 SDK 1.32.2 stdio·HTTP, 50/50)는 A 증빙이며, B UI ↔ 실제 host ↔ 실제 MCP 서버 완주는 호스트 구현 후.
- **소비자 레포 `HDAI/HD2AI`, `CHAI/CH2AI`**: 접근·수정·실등록/발견/실행 모두 **NOT RUN**(설정 예시는 합성 placeholder, 실제 키/비밀 없음).
- **실모델(LLM) E2E** — NOT RUN.
- **독립 QA(Duet/Futaba)** — 이 통합 후보 제출 후 수행.
- **`r12-perf.spec.ts`** — 기본 skip 9건. A의 `mcpilot0001-compat.test.ts` — `MCPILOT_DIR` 미설정으로 1 skipped.

## 5. 통합 후보 상태 / 남은 것

1. 이 브랜치(`feat/r20-agent-integration`)가 A+B 통합 후보 — Draft PR(base `beta`, **DO NOT MERGE — R2.0 candidate**).
2. Futaba(Duet) 독립 QA: A+B 정합(exact SHA), 등록/해제·권한·세션 차단·allow/ask/deny·오류 봉투·파일/세션/revision/digest·실제 `initialize→tools/list→tools/call→save/reopen`.
3. Actual native host 브리지 구현(Desktop)은 별도 단계 — B 계약(`OfficeMcpHostBridge`)은 그 구현이 그대로 채울 수 있는 경계다.
