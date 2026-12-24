# WO-PK0026-R20-0001 — Pickle A (Core + MCP Module) Engineering Report

- 이슈: `HyangDan2/PKPilot0026#86` (`WO-PK0026-R20-0001-REV00 — Office MCP Module / Agent Integration`, Acting PO Hatsuyuki `EXECUTE`)
- 담당: **Pickle A** (Core + MCP Module, A 1~3단계)
- 브랜치: `feat/r20-agent-integration-a` · **base exact SHA**: `0dcfe41b7988d103f5c2c659e2641f512c54e936` (`beta`, R1.3 Engineering Closure)
- 모듈: `@pkpilot0026/office-mcp-module` (`packages/office-mcp-module`) — `office@2.0.0`, 도구 manifest `1.0.0`
- Draft PR: 이 브랜치의 PR (base `beta`, Draft) — **R1.3/beta 병합 금지, B 통합용 Draft**

## 1. 한눈에 보는 결과

| 항목 | 결과 |
| --- | --- |
| 도구 인벤토리 | Contract v1.3.0 **118함수** 전수 + 생명주기 6 = **124도구** ([`TOOL_INVENTORY.md`](./TOOL_INVENTORY.md), [`TOOL_INVENTORY.json`](./TOOL_INVENTORY.json)) |
| 도구 목록 다이제스트 | `3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a` |
| 도구 이름 | `functionId.replaceAll('.', '_')` 단일 기계 투영(118 1:1, 패턴 위반 0) — frozen MCPilot0001 정책과의 충돌은 [`COMPATIBILITY.md`](./COMPATIBILITY.md) |
| 계약 단일 정본 | `registry.ts`(이름·스키마·버전·효과) · `policy.ts`(효과→권한) · `errors.ts`(오류 14 모듈 + 11 엔진 + 10 플랫폼) |
| 권한 기본 정책 | read 29·validate 1·session 1 = `allow` / mutation 79·create 3 = `ask` / delete 11 = `deny` / external-send·미등록 = `deny` |
| SDK 호환 | frozen `MCPilot0001 v0.1.0-alpha`(MCP `2025-11-25`, `@modelcontextprotocol/sdk@1.32.2`) Runtime·SchemaStore(124/124)·Harness 실호환 |
| stdio E2E | 공식 SDK client로 initialize→tools/list(124)→tools/call, 3형식 생성/읽기/부분수정/검증/저장/재개방 + 부정 18종 — **PASS** |
| Streamable HTTP | frozen `startHttpServer` `/mcp` loopback+Bearer, 무인증 401 · 두 세션 `SESSION_MISMATCH` — **PASS** |
| E2E 체크 | **50 / 50 PASS** — [`evidence/mcp-e2e-evidence.json`](./evidence/mcp-e2e-evidence.json) |
| vitest (MCPilot0001 미설정, CI) | 97 files passed / 1 skipped, **1114 passed / 1 skipped** |
| vitest (`MCPILOT_DIR` 설정, 로컬) | 98 files / **1115 passed** |
| typecheck (packages·node·apps·adapters·cli·mcp) | PASS |
| workbench build | PASS (`✓ built in 587ms`) |
| MCPilot0001 core·소비자 레포·워크플로·`main`/`beta`/Pages | **변경 없음** |
| 소비자 실연결(HDAI/HD2AI·CHAI/CH2AI)·실모델 E2E·실기 | **NOT RUN** (경계·승인 범위, §7) |

## 2. 산출물 (브랜치 변경 파일)

**패키지 — `packages/office-mcp-module/`**
- `src/types.ts` — frozen `@mcpilot/sdk` `McpModule`/`ToolDefinition`/`ToolResult`/`ExecutionContext` 구조 미러 타입 + 모듈 옵션
- `src/errors.ts` — 오류 단일 표(`OFFICE_ERROR_DEFINITIONS`)·`officeErrorResult`·정규화
- `src/policy.ts` — 효과 분류 단일 표(read/delete 동사, creates) · 기본 권한 · 배치/트랜잭션 하위 명령 우회 차단
- `src/registry.ts` — **도구 단일 정본**(엔진 118 = `createAgentTools` 재사용 + 생명주기 6, 봉투 스키마, 설명, 다이제스트)
- `src/workspace.ts` — 허용 workspace 경로 경계(절대경로·`..`·심볼릭 링크·루트 탈출 차단, realpath)
- `src/documents.ts` — 세션 바인딩·열기/생성/저장/닫기/검증/목록·리비전·원본 digest·원자적 저장(temp+rename)
- `src/module.ts` — `createOfficeMcpModule()` 조립(정책→승인→실행→봉투/오류 결과), `invokeAgentTool` 재사용
- `src/index.ts` — 공개 API
- `test/office-mcp-module.test.ts` — 단위·정책·부정 경로 **17 tests**
- `test/mcpilot0001-compat.test.ts` — frozen MCPilot0001 실호환(선택 실행, 미설정 시 skip)

**도구·문서·증빙 — `docs/engineering-a/wo-r20-a/`**
- `CONTRACT.md` — A 확정 계약(도구 정본/권한/파일·세션·리비전·digest/transport/B 합의)
- `COMPATIBILITY.md` — frozen MCPilot0001 표면·충돌·실호환 검증
- `CLIENT_CONNECTION_GUIDE.md` — HDAI/HD2AI·CHAI/CH2AI 등록/발견/실행 인터페이스 + `examples/office-mcp.client-config.example.json`
- `TOOL_INVENTORY.{json,md}` · `CAPABILITY_MATRIX_MCP.md` — 레지스트리에서 결정론적 생성
- `evidence/mcp-e2e-evidence.json` — E2E 50검사·산출물 SHA-256·파트 보존 비교
- `tools/office-mcp-stdio-server.ts` · `tools/office-mcp-http-server.ts` — frozen MCPilot0001 Runtime에 모듈만 등록하는 server entry
- `tools/mcp-e2e.ts` — 공식 SDK client E2E(stdio·HTTP·승인 거부·취소·해제/재부착)
- `tools/build-tool-inventory.ts` — 인벤토리·capability matrix 생성기

**루트 설정(최소)**
- `package.json` — `typecheck` 체인에 `typecheck:mcp` 추가 (`tsc -p packages/office-mcp-module/tsconfig.json`)
- `vitest.config.ts` — `@pkpilot0026/office-mcp-module` alias
- `package-lock.json` — 신규 workspace 링크(`packages/office-mcp-module`)만 추가, 외부 의존성 추가 0

## 3. 구현 요약

### 3.1 재사용 — 중복 엔진·자체 서버 없음
- 도구 기술자는 `@pkpilot0026/mcp-adapter` `createAgentTools(manifests)` 그대로, 실행은 `invokeAgentTool(session, functionId, input, { expectedRevision, includeDocument })` 그대로다.
- 열기·편집은 `PptxDocument`·`DocxDocument`·`XlsxDocument`(`@pkpilot0026/xlsx/session`), 생성은 `createPptx`·`createDocx`·`createWorkbook`+`writeXlsxBrowser`만 쓴다. 새 Office 엔진 로직 0.
- MCP 서버 프레임워크는 만들지 않는다. 서버 entry는 frozen `MCPilot0001` `McpilotRuntime` + `startStdioTransport` / `startHttpServer`만 호출한다.
- `adapters/mcp`·`adapters/node`·엔진 패키지 소스는 **수정하지 않았다**.

### 3.2 도구 단일 정본
- `registry.ts`가 124도구의 이름·설명·입출력 스키마·다이제스트·효과·기본 권한·오류 코드·버전을 생성한다.
- 엔진 도구 입력 봉투: `{ documentId, input, expectedRevision?, includeDocument? }` — `input`은 manifest 입력 스키마와 깊은 동등.
- 출력은 manifest 출력 스키마(`ExecutionResult` 봉투 또는 `CreatedDocumentBytes`)와 일치하고 MCPilot0001 `outputValidator`를 통과한다.

### 3.3 권한 정책 — host 승인 연동
- `read/inspect/validate/session` → `allow`, `mutation/create` → `ask`, `delete` → `deny`.
- `ask`는 host `approval(request)` 훅이 `true`일 때만 실행. 훅 없음/거부/예외 → `APPROVAL_REQUIRED`(실행 전 거부).
- `*.batch.execute`·`*.transaction.apply` 하위 `functionId`도 같은 정책으로 검사 — 배치 안의 `pptx.slide.delete`로 삭제 deny 우회 불가(`PERMISSION_DENIED`).
- host 권한 재정의는 모듈 생성 시 코드(`permissions`)로만; MCP 인자로 권한 변경 불가. 미등록 키는 생성 시 throw.

### 3.4 파일·세션·리비전·원본 digest
- host가 등록한 `{ id, root }` workspace의 상대 경로만 허용. 절대 경로·`..`·빈 세그먼트·백슬래시·NUL·심볼릭 링크 구성요소·루트 탈출 → `PATH_OUTSIDE_WORKSPACE`.
- 문서는 연 MCP 세션에만 바인딩 → 타 세션 접근 `SESSION_MISMATCH`, 미오픈 `DOCUMENT_NOT_FOUND`.
- mutation·저장은 `expectedRevision` 필수(`REVISION_REQUIRED`), 불일치 `STALE_REVISION`(문서 무변경).
- 저장 전 디스크 `sha256`을 `savedDigest`와 비교 → 외부 변경 시 `EXTERNAL_MODIFICATION`(덮어쓰지 않음). 저장은 temp 파일 + `rename`으로 원본 보존, 변경 없으면 `noOp:true`.

## 4. 검증 결과

### 4.1 vitest — `packages/office-mcp-module/test/office-mcp-module.test.ts` (17 tests PASS)
- 레지스트리 5: 124도구/이름 유일·패턴·1:1 투영 / schema 재사용 깊은 동등 / 효과·권한 분류 / 설명·오류·버전 / 잘못된 설정 fail-closed
- 계약 12: workspace 경계(트래버설·절대·백슬래시·빈 세그먼트·심볼릭 링크) / **XLSX·PPTX·DOCX 생성→읽기→부분수정→검증→저장→재개방 + 비대상 파트 해시 보존** / no-op 저장 / 권한 정책(삭제 deny·배치 우회·승인 재정의) / 리비전 / 외부 변경 digest 불일치 / 교차 세션 / 잘못된 인자·엔진 실패·사전 취소·승인 대기 중 취소 / create 바이트 도구 2종 / FILE_EXISTS·스펙 위반·UNSUPPORTED_FORMAT
- 모든 성공 결과를 도구 `outputSchema`로 코어 `validateSchema` 검증(`expectOutputValid`).

### 4.2 E2E — 공식 SDK `1.32.2` client + frozen MCPilot0001 Runtime (`mcp-e2e.ts`)
- **50 / 50 PASS**: stdio 37 · 승인 기본 거부 서버 4 · Streamable HTTP 5 · in-process 취소·분리/재부착 4.
- 대표 산출물(합성 fixture, [`evidence/mcp-e2e-evidence.json`](./evidence/mcp-e2e-evidence.json)):
  - XLSX `e2e/q1.xlsx` — original `294b1c1e…a041f` → saved `19851219…fd409`, 4181→4204 bytes, changed `xl/worksheets/sheet1.xml`만, 비대상 파트 동일
  - PPTX `e2e/deck.pptx` — saved `fcdc5d98…`, changed `ppt/slides/slide2.xml`만, 비대상(슬라이드1·테마·레이아웃·노트) 동일, 재개방 `gamma`/`beta` 확인
  - DOCX `e2e/report.docx` — changed `word/document.xml`만, 비대상 파트 동일, 재개방 `Edited body` 확인
  - (정확한 전체 64자 hex는 evidence JSON `stdio.artifacts.{xlsx,pptx,docx}`)
- 부정 경로 PASS: `pptx_slide_delete` → `PERMISSION_DENIED` / 배치 내 삭제 → `PERMISSION_DENIED` / `expectedRevision` 누락 → `REVISION_REQUIRED` / 불일치 → `STALE_REVISION` / 인자 누락 → `INVALID_ARGUMENTS`(플랫폼 Ajv) / 미등록 도구 → `-32602` / `../escape`·`/etc/passwd` → `PATH_OUTSIDE_WORKSPACE` / 미등록 workspace → `WORKSPACE_NOT_FOUND` / 없는 파일 → `FILE_NOT_FOUND` / 미오픈 문서 → `DOCUMENT_NOT_FOUND` / 실패 후 revision 불변 / 승인 기본 거부 서버에서 `APPROVAL_REQUIRED`·조회 허용 / HTTP 무인증 401 / HTTP 다른 세션 `SESSION_MISMATCH` / 사전 취소 `TOOL_CANCELLED` + revision 불변 / 모듈 해제·재등록 124→0→124.
- HTTP 실패(응답 검증): `http.unauth.401`.

### 4.3 frozen MCPilot0001 실호환
- `McpilotRuntime.create({ modules: [office] })` 등록 성공 — Ajv 2020-12 strict SchemaStore가 124도구 입력·출력 스키마 전부 컴파일.
- `MCPILOT_DIR` 설정 시 `mcpilot0001-compat.test.ts` PASS(등록·INVALID_ARGUMENTS·출력 검증·취소·PERMISSION_DENIED·해제). 미설정 시 skip.
- 상세는 [`COMPATIBILITY.md`](./COMPATIBILITY.md).

### 4.4 수정 전 FAIL → 수정 후 PASS (회귀 증거)
- **결함**: `OfficeDocumentManager.open`이 `detectFormat(bytes)`를 예외 처리 없이 호출해, OPC가 아닌 파일에서 `detectFormat`이 던지는 `PackageError(INVALID_PACKAGE)`가 그대로 새어 나갔다(문서화된 `UNSUPPORTED_FORMAT` 대신).
- 수정 전: `packages/office-mcp-module/test/office-mcp-module.test.ts` **1 failed / 17** — `expected 'INVALID_PACKAGE' to be 'UNSUPPORTED_FORMAT'` (로그 `/workspace/pk26-r20a-before-detect-format.log`)
- 수정 후: 동일 테스트 **17/17 passed** (로그 `/workspace/pk26-r20a-after-detect-format.log`)
- 수정: `detectFormat`을 try/catch로 감싸 null → `UNSUPPORTED_FORMAT`.
- 개발 중 리뷰로 고친 추가 결함: `workspace.ts` 경로 순회에서 중간 디렉터리가 없을 때 나머지 세그먼트를 이어 붙이지 않던 문제(중첩 `create` 경로 오해석) — 수정 후 중첩 경로 테스트 PASS.
- 기존 `adapters/mcp` 분류와의 차이(테스트로 고정): `isWritingFunction('xlsx.sheet.read'|'pptx.capability.inventory'|'pptx.ref.refresh') === true`(쓰기 오분류) → 모듈 정책은 `read`/`allow`. 어댑터는 수정하지 않고 모듈의 효과 표가 바로잡는다.

### 4.5 전체 회귀
- `npm run typecheck` PASS (packages·node·apps·adapters·cli·mcp)
- `npm test`(MCPilot0001 미설정, CI 조건) **97 files passed / 1 skipped, 1114 passed / 1 skipped** (기존 1114-17=1097 + 신규 17; skip 1 = 선택 compat)
- `MCPILOT_DIR=<frozen> npm test` **98 files / 1115 passed**
- `npm run build` PASS (`✓ built in 587ms`)

## 5. Pickle B 통합용 계약 요약

- `CONTRACT.md` §6 참조. 핵심: `createOfficeMcpModule({ workspaces, approval, permissions? })`를 B host가 조립해 MCPilot0001 Runtime에 등록. host는 workspace 등록(파일 접근 권한)과 승인 UI 훅을 소유한다.
- 도구 이름은 `functionId.replaceAll('.', '_')`(예: `pptx.text.set`→`pptx_text_set`), 원본 id는 description·`meta.functionId`에 유지.
- 엔진 도구 인자 봉투 `{ documentId, input, expectedRevision? }`, 결과 `structuredContent = { ok, value?, meta:{ functionId, functionVersion, documentType, revisionBefore, revisionAfter, changedParts }, tool, documentId, document? }`.
- 오류는 `isError:true` + content JSON `{ status:'error', code, message, recoverable, documentUnchanged, details? }`; 삭제 11도구는 기본 `deny`.
- transport: Desktop/Native host가 stdio 서버(또는 loopback+Bearer Streamable HTTP)를 띄운다. 브라우저 단독에서 임의 파일 접근·서버 실행 금지.
- R1.3 Workbench/Desktop·Pages·`main`/`beta`·워크플로는 이 브랜치에서 변경 없음.

## 6. 재현 명령

```bash
# 패키지 단위 테스트 (CI 조건 — MCPilot0001 없이)
npx vitest run packages/office-mcp-module/test/office-mcp-module.test.ts

# frozen MCPilot0001 실호환 선택 테스트
MCPILOT_DIR=/abs/path/to/MCPilot0001 npx vitest run packages/office-mcp-module/test/mcpilot0001-compat.test.ts

# 표준 SDK client E2E (stdio + HTTP + 승인 거부 + 취소) → evidence JSON 갱신
MCPILOT_DIR=/abs/path/to/MCPilot0001 npx tsx docs/engineering-a/wo-r20-a/tools/mcp-e2e.ts

# 인벤토리 · capability matrix 재생성
npx tsx docs/engineering-a/wo-r20-a/tools/build-tool-inventory.ts
```

## 7. 미검증 · 차단 (정직 표기)

| 항목 | 상태 | 사유 / 다음 단계 |
| --- | --- | --- |
| HDAI/HD2AI·CHAI/CH2AI 실연결·실모델 E2E | **NOT RUN** | 소비자 레포 변경·실환경 키/승인이 각 레포 PO 별도 승인 범위. `CLIENT_CONNECTION_GUIDE.md`의 인터페이스·예시만 제출 |
| Workbench/Desktop GUI 통합(모듈 on/off·파일 등록 UI) | **NOT RUN** | Pickle B 범위 |
| 실기(Windows/macOS Desktop) | **NOT RUN** | B/별도 UAT 트랙. 이번 A는 Node 22 Linux 실행 증거만 |
| `MCPilot0001` 포터블 모듈 아티팩트(.tgz+Module Manifest) 카탈로그 등록 | **NOT RUN(선택 범위)** | 같은 `McpModule`을 번들하면 플랫폼 `ModuleLoader` 계약에 실을 수 있음. 미수행 |
| MCP `2025-03-26` 이하 client에서 `structuredContent` 미지원 | 해당 시 content JSON만 제공 | MCPilot0001이 구조화 content gating을 담당(플랫폼 계약) |
| `MCPilot0001` 공개 여부 | **비공개 저장소**(연결된 계정 read-only 접근으로만 검증) | 공개 CI에는 없으므로 compat 테스트는 `MCPILOT_DIR` 미설정 시 skip. E2E 증빙 JSON으로 대체 |

## 8. 불변 경계 준수

- `main`·`beta` 병합/변경 없음, 기존 GitHub Pages UAT 후보 불변, 태그·Release·Production 배포 없음.
- `.github/workflows/*` 무변경. `apps/workbench`·`apps/desktop` 변경 없음.
- `MCPilot0001` core·contracts·sdk·transports 무수정(읽기·실행 참조만). 소비자 레포 무수정.
- 자체 MCP 서버 프레임워크·별도 Office 엔진·새 Agent/Planner/LLM/Gateway 없음.
- 비공개 설정·키·운영 데이터·비공개 SDK 소스·비공개 커밋 SHA를 공개 레포에 기록하지 않음(`mcp-e2e.ts`는 `MCPILOT_DIR` 환경 변수만 사용).
- 커밋 작성자: `HD2 <chunxiang2022@gmail.com>`.
