# WO-0005A — ENGINEERING REPORT

**PKPilot0026 — Office Standalone** · Core & Document Engineering / Pickle A
작성 2026-12-12 · 분기 기준 `origin/beta` = `87e6664` (WO-0004A 머지 완료)
브랜치 `feat/wo-0005-a` → PR **#25** → 스쿼시 머지 **`100bc9a`** (2026-12-11T17:24:21Z)
beta 통합 HEAD = **`f53a544`** (B의 WO-0003B 머지 포함) — 이 HEAD에서 464 테스트·E2E 48·패리티 16/16 재확인
범위: **WO-0005A — Runtime Parity & Headless Execution (A501~A506, Gate A5)**

## 1. 요약

| 항목 | 결과 |
| --- | --- |
| 공용 계약 | **v0.4.0 → v0.5.0** (전부 추가: 런타임 어댑터·Headless 보고·패리티 관측·함수 manifest) |
| 함수 스키마 export | **PPTX 40 + DOCX 34 = 74 함수** 전수 물질화 · manifest 2종 `validate` PASS |
| 런타임 패리티 | **Node · Chromium 페이지 · Web Worker · B의 Workbench 페이지** 4런타임 × 4시나리오 = **16/16 비교 PASS, 차이 0** |
| Node 실행 | `adapters/node` 신규 · 경로 IO·포맷 판별·headless 호출·구조화 오류 (`RUNTIME_*` 6종) |
| Headless CLI | `functions`·`manifest`·`schema`·`tools`·`export` 추가 (총 20명령) |
| Agent/MCP 경로 | manifest → 도구 기술자 **74개 자동 생성**, 호출은 엔진 `execute()` 직행 |
| 단위 테스트 | 브랜치 **455/455**(41파일) · **beta 통합 464/464**(42파일, B의 B3 포함) — WO-0005A 신규 **25건** (Gate A5 19 + CLI 6) |
| typecheck / build / E2E | **PASS** / **PASS** / 브랜치 **32/32** · **beta 통합 48/48** |
| beta 통합 재검증 | `100bc9a`(PR #25) 위에 B의 `2345a4a`·`5b0d2da`·`f53a544`가 올라간 **`f53a544`**에서 테스트·타입·빌드·E2E·패리티 전부 재실행 PASS |
| Gate A5 | **PASS** (미검증 항목은 §9에 UNVERIFIED로 분리) |

핵심 결론: 엔진 코드는 한 줄도 런타임을 분기하지 않는다. Node·브라우저 페이지·Worker·
Workbench 페이지가 **같은 번들**로 같은 시나리오를 돌려 export 바이트까지 동일한 sha256을
냈고, 그 과정에서 **트랜잭션 id가 모듈 전역 카운터에 의존해 같은 문서·같은 순서인데도
프로세스 상태에 따라 달라지는 결함**을 찾아 문서 단위 카운터로 고쳤다(§5.4).

## 2. A501 — Node.js Runtime Execution

### 2.1 새 패키지 `adapters/node` (`@pkpilot0026/node-adapter`)

엔진은 파일 시스템을 모른다. Node에서 엔진을 쓰는 **유일한 표면**을 어댑터 하나로 모았다.

| 표면 | 구현 |
| --- | --- |
| IO | `nodeIO.read/write/stat` (`node:fs/promises`) — 실패는 그대로 던지고 호출부가 구조화 |
| 포맷 판별 | `detectFormat(bytes)` — 확장자가 아니라 OPC 메인 파트(`ppt/presentation.xml`·`word/document.xml`) |
| 엔진 선택 | `nodeRuntime.open(format, bytes)` — `pptxEngine`·`docxEngine`(같은 Common Engine) |
| 능력 보고 | `capabilities: { readPath, writePath, nativeFileDialog:false, download:false, worker:true }` |
| 포맷 목록 | `formats() → ['pptx','docx']` — XLSX는 싣지 않는다(없는 능력을 흉내내지 않음) |
| 파일 API | `openDocumentFile`·`createDocumentFile`·`exportDocumentFile`·`invokeOnFile`·`runPlanOnFile` |

생성은 `@pkpilot0026/pptx/create`·`@pkpilot0026/docx/create`에 위임한다 — 어댑터에 문서
연산 로직은 0줄이다. **검증**: `tests/core/gate-a5.test.ts`가 능력 보고·포맷 거부·열기·
inspect를 실제 파일로 확인한다.

### 2.2 런타임 어댑터 계약 (계약 v0.5.0)

```ts
interface RuntimeAdapter {
  kind: 'node' | 'browser' | 'worker' | 'tauri-webview' | 'unknown';
  capabilities: RuntimeCapabilities;      // readPath·writePath·nativeFileDialog·download·worker
  engines: Partial<Record<DocumentFormat, OfficeEngine>>;  // 런타임별 엔진 fork 금지
  io: RuntimeIO | null;                   // 브라우저처럼 경로 IO가 없으면 null
  formats(): DocumentFormat[];
  open(format, input, options?): Promise<DocumentSession>;
}
```

브라우저(Workbench)는 `io: null` + File API로 같은 계약을 만족한다. 계약에 **경로 기반
IO를 선택(`| null`)** 으로 둔 이유가 이것이다 — 런타임이 할 수 없는 일을 계약이 요구하지
않는다.

## 3. A502 — Headless Function Invocation

### 3.1 단일 실행 경로

`packages/core/src/headless.ts`의 `invokeFunction(session, {functionId, request,
expectedRevision?})`가 **모든 런타임의 유일한 실행 함수**다. 하는 일:

1. `session.execute()`로 위임(커널이 스키마 선검증·낙관적 잠금·롤백·변경 파트·리비전을 그대로 강제)
2. 요청/값 다이제스트 계산 — 값 다이제스트는 **실행 시간 키를 제거**한 정규 JSON의 sha256
3. 오류는 `OperationError`로 정규화(메시지는 사람용, 비교용 다이제스트에서는 제외)
4. 미지원 기능 목록을 정렬해 함께 보고

`runHeadlessPlan(session, plan, {stopOnFailure, export})`는 호출 연쇄 + 최종 내보내기를
한 번에 수행하고 `exportDigest`·`byteLength`·`finalRevision`을 남긴다. 실패한 단계 뒤는
`stopOnFailure`(기본 true)로 실행하지 않으며, 그 경우에도 문서는 바이트 동일하다(CC-06
계약을 그대로 따름 — 테스트로 확인).

### 3.2 CLI (`apps/cli`, `hd2lab-office`)

기존 15명령에 5개를 추가해 **총 20명령**. 요구된 7개 기능의 대응:

| 요구 | 명령 |
| --- | --- |
| Document Create | `create <out> [--format] [--title]` |
| Document Open / Inspect | `inspect <file>` (PPTX/DOCX 자동 판별) |
| Function Inventory | **`functions [--format]`** — manifest 기반, 파일 불필요 |
| Capability Inventory | `capability <file>` (+ `functionCount`) |
| Command Execution | `exec <file> <functionId> [--request] [--out]` — `invokeFunction` 경유 |
| Document Export | **`export <file> --out FILE`** — 변경 없으면 원본 바이트 |
| Structured Error Output | 모든 실패가 `{ok:false, error:{code,…}}` JSON, 사용법 오류는 `CLI_USAGE` + 종료 64 |

추가: **`manifest`**(A504 스키마 export 파일 출력+digest), **`schema <functionId>`**(요청
사전 검증), **`tools`**(Agent/MCP 도구 74개).

### 3.3 MCP / Agent 호출 어댑터 (`adapters/mcp`)

MCP 서버는 R2.0 범위이므로 구현하지 않았다. 대신 그 서버가 쓸 **계약과 실행 경로**를
고정했다:

- `createAgentTools(manifests)` — manifest에서 `tools/list` 모양(74개)을 자동 생성.
  쓰기/조회는 동사로 분류(`inspect·list·find·capability·status·state·check` = 읽기).
- `invokeAgentTool(session, tool, args, {includeDocument})` — 도구 이름 = 함수 id,
  `invokeFunction` 경유. 결과에 `changedParts`·`revision`·(요청 시) base64 바이트.
- `toolListJson(manifests)` — 도구 목록 digest 포함(목록이 빌드마다 흔들리지 않는지 비교).

## 4. A504 — Function Schema Export

### 4.1 생성 구조

```
카탈로그(FunctionRegistryEntry)          입력 스키마 레지스트리            출력 스키마
        └──────────────┬──────────────────────────┘
                       ▼
        buildFormatManifest(source)  ← packages/core
                       ▼
        PPTX_MANIFEST(40) · DOCX_MANIFEST(34) → FormatFunctionManifest
                       ▼
        validateFormatManifest()  ← 누락·불일치 0 일 때만 Gate PASS
```

- **입력 스키마 단일 소스**: `PPTX_INPUT_SCHEMAS`/`DOCX_INPUT_SCHEMAS`는 엔진이
  `execute()` 검증에 쓰는 **바로 그 객체**를 담는다(사본 없음). 테스트가 객체 동일성
  (`toBe`)과 schema id 일치를 전 함수에 대해 확인한다.
- **출력**: 모든 함수가 `ExecutionResult` 봉투 스키마를 갖고, 값 스키마가 있는 함수는
  그 값으로 세분화된다(PPTX 5 · DOCX 2). 생성 함수(`creates: true`)는 `document-bytes`
  전송 스키마(base64 + byteLength + sha256)를 쓴다.
- **생성 요청도 검증**: `pptx.presentation.create`/`docx.document.create`의 입력 스키마를
  새로 만들고 `createPptx()`/`createDocx()`가 라이브러리를 부르기 **전에** 검증한다.
  (그전까지 생성 함수 2건은 카탈로그에만 스키마 id가 있고 실제 스키마가 없었다 — export
  대상 누락이었다.)
- **digest**: manifest에서 자기 자신을 뺀 정규 JSON의 sha256.
  PPTX `51987a54…415e3`, DOCX `4a600f2e…81bf9`.

### 4.2 검증 규칙 (`validateFormatManifest`)

중복/누락 함수, `format.` 접두 불일치, 미물질화 입력 스키마, 빈 스키마 id, `required`에만
있는 키, 타입 없는 스키마 노드, 정의 없는 오류 코드, `creates ↔ outputKind` 불일치,
빈 증거 파일, digest 불일치, `functionIds` 순서 불일치 — 11종을 위반으로 보고한다.
부정 통제(오류 코드를 `NOT_A_CODE`로 바꾼 manifest)로 실제로 실패하는 것을 테스트했다.

> 자유 형식 객체 스키마(`{type:'object'}`) 3건(template 값 맵·중첩 request)은 pass-through
> 페이로드라 위반으로 보지 않는다(엔진 검증기에서 "아무 객체"로 통과).

## 5. A503 — Browser / Node Execution Parity

### 5.1 방법

시나리오 정의(`tests/core/parity/scenarios.ts`)를 **한 벌** 두고, 같은 엔진 번들을 네
런타임에 올린다. 요청은 정적 JSON이고, 이전 단계 값이 필요할 때만 `$fromStep` 참조를 쓴다
(`{"$fromStep":"s5","path":"transactionId"}` — 해석 후 요청으로 실행·다이제스트).

| 런타임 | 실행 방식 |
| --- | --- |
| `node` | esbuild 번들을 Node에서 그대로 eval (코드 경로 분기 0) |
| `chromium-page` | Chromium 페이지에 번들 주입(`addScriptTag`) |
| `chromium-worker` | 페이지가 만든 Web Worker(DOM 없음)에서 같은 번들 |
| `workbench-page` | **B의 정적 Workbench 페이지**(`apps/workbench/dist/index.html`) 위에서 |

부수 검증: 번들에 Node 빌트인 **0개**, 번들 587KB.

### 5.2 비교 항목 (계약 `PARITY_COMPARED_FIELDS`)

문서 인벤토리·객체 인벤토리·파트 다이제스트·리비전(전/후), 호출별 `ok`·`errorCode`·
`errorDigest`·`changedParts`·`revisionAfter`·`requestDigest`·`valueDigest`, Capability,
오류 계약, export 바이트 sha256. **실행 시간·ZIP 타임스탬프는 `nonDeterministic`으로 분리**
(비교 제외). ZIP은 고정 mtime(1980-01-01)이라 export 바이트까지 동일하지만, 그 사실에
의존하지 않도록 플래그로 구분한다.

### 5.3 결과

| 시나리오 | 단계 | 오류 코드(의도) | export sha256(4런타임 동일) |
| --- | --- | --- | --- |
| `pptx-inspect-edit-transaction-export` | 9 | — | `14b0fc78bb33b888…` |
| `pptx-error-contract` | 5 | INVALID_REQUEST·TARGET_NOT_FOUND·UNSUPPORTED_FEATURE·STALE_REVISION | `fadf6cc411ea3800…` (= 원본, 무변경) |
| `docx-inspect-edit-export` | 5 | — | `fe5878d7c4733c8b…` |
| `docx-error-contract` | 3 | TARGET_NOT_FOUND·INVALID_REQUEST×2 | `9b68a49caf8633e4…` (= 원본, 무변경) |

**16개 비교(4런타임 × 4시나리오) 차이 0**. 오류 시나리오의 export가 원본 해시 그대로라는
것이 "실패는 무변경" 계약의 런타임 간 증거다.

### 5.4 패리티 과정에서 찾은 결함 — 트랜잭션 id의 전역 카운터

같은 프로세스에서 같은 시나리오를 두 번 돌리면 `pptx.transaction.begin`의 값이 달라졌다.
원인: `packages/core/src/transaction.ts`가 일련번호를 **모듈 전역 변수**에 두어 프로세스가
지금까지 몇 개의 문서를 열었는지에 id가 의존했다(`tx:<rev>:<전역 n>`).

- 영향: 실행 순서만 같으면 문서 단위로 재현돼야 할 트랜잭션 id가 프로세스 이력에 따라
  달라져, 감사 로그 대조와 런타임 패리티가 깨진다.
- 수정: 카운터를 `TransactionManager` 인스턴스(문서) 단위로 옮겼다. 기존 테스트 455건과
  E2E 32건에 영향 없음.
- 검증: `gate-a5.test.ts` "같은 시나리오를 두 번 실행하면 다이제스트가 완전히 같다".

## 6. A506 — Runtime Error Contract

엔진 오류(`ErrorCode` 11종)와 런타임 오류를 **분리**했다.

| 코드 | 단계 | 의미 |
| --- | --- | --- |
| `RUNTIME_IO_NOT_FOUND` | io | 경로 없음(ENOENT/ENOTDIR) |
| `RUNTIME_IO_DENIED` | io | 권한(EACCES/EPERM) |
| `RUNTIME_IO_INVALID` | io | 디렉터리·잘못된 인자(EISDIR/EINVAL/ENAMETOOLONG) |
| `RUNTIME_INVALID_CONTAINER` | format | ZIP/OPC로 열 수 없다(OOXML 아님·잘림) — `engineCode: INVALID_PACKAGE` 보존 |
| `RUNTIME_UNSUPPORTED_FORMAT` | format | 이 어댑터가 싣지 않은 포맷(예: XLSX) |
| `RUNTIME_UNAVAILABLE` | runtime | 런타임이 지원하지 않는 표면 |
| `RUNTIME_INTERNAL` | runtime/engine | 그 외(엔진 오류는 `stage:'engine'` + `engineCode`) |

`RuntimeErrorReport`는 `recoverable`·`documentUnchanged`를 함께 보고한다. 엔진 오류는
`stage:'engine'`으로 감싸 **어느 계층이 실패했는지** 호출자가 구분할 수 있게 했다.

## 7. A505 — Adapter Integration Manual

| 문서 | 내용 |
| --- | --- |
| `adapters/node/README.md` | Node 어댑터 사용법·오류 매핑·파일 API |
| `adapters/mcp/README.md` | Agent 도구 생성·호출·전송 형태, R2.0 연결 지점 |
| `apps/cli/README.md` | 20명령·종료 코드·JSON 출력 계약, manifest/schema 사용 |
| 이 문서 §2~§6 | 계약·패리티·오류 계약의 근거 |

B의 Desktop(Tauri WebView) 통합 절차는 `HANDOFF_TO_B.md` §3에 명령 단위로 적었다.

## 8. 구현 파일

| 파일 | 변경 |
| --- | --- |
| `packages/contracts/src/runtime.ts` | 신규 — `RuntimeAdapter`·`RuntimeCapabilities`·`RuntimeErrorReport`·`RUNTIME_ERROR_CODES` |
| `packages/contracts/src/headless.ts` | 신규 — Headless 보고·패리티 관측·manifest 타입 |
| `packages/contracts/src/format.ts` | `CONTRACT_VERSION` `0.5.0`(추가만) |
| `packages/core/src/canonical.ts` | 신규 — 정규 JSON·`digestStable`(실행 시간 제외)·`utf8Bytes` |
| `packages/core/src/headless.ts` | 신규 — `invokeFunction`·`runHeadlessPlan`·문서 요약·오류 다이제스트 |
| `packages/core/src/parity.ts` | 신규 — 시나리오 관측·`$fromStep` 해석·`compareParity` |
| `packages/core/src/function-manifest.ts` | 신규 — manifest 생성·검증·봉투 스키마 |
| `packages/core/src/document.ts` | `KernelOperation.schemaId`(추가) |
| `packages/core/src/transaction.ts` | 트랜잭션 일련번호를 문서 단위로(패리티 결함 수정) |
| `packages/pptx/src/schemas.ts` | 입력/출력 스키마 레지스트리·생성 입력 스키마 |
| `packages/docx/src/schemas.ts` | 동일 |
| `packages/{pptx,docx}/src/manifest.ts` | 신규 — 포맷 manifest |
| `packages/{pptx,docx}/src/create/index.ts` | 생성 입력 스키마 선검증 |
| `packages/{pptx,docx}/src/document.ts` | `schemaId` 부착·`functionInventory()` |
| `adapters/node/**` | 신규 패키지 — Node 런타임 어댑터 |
| `adapters/mcp/src/index.ts` | Agent 도구 기술자·호출 경로 |
| `apps/cli/src/index.ts` | `functions`·`manifest`·`schema`·`tools`·`export`·구조화 사용법 오류·stdout 잘림 수정 |
| `tests/core/parity/**` | 시나리오·실행 엔트리·프로세스 호스트 |
| `tests/core/gate-a5.test.ts` | Gate A5 19건 |
| `tests/core/cli.test.ts` | CLI 6건 추가 |
| `docs/engineering-a/wo-0005/tools/parity-harness.mjs` | 4런타임 패리티 증거 생성기 |
| `package.json` | `typecheck:adapters`·`typecheck:cli`·`qa:parity` 추가 |
| `package-lock.json` | `adapters/node` 워크스페이스 항목 1개(11줄) |

## 9. 한계와 UNVERIFIED

| 항목 | 상태 | 설명 |
| --- | --- | --- |
| 실제 Tauri WebView 실행 | **UNVERIFIED** | `apps/desktop`(B 소유)을 이 환경에서 빌드·실행하지 못했다. 같은 번들을 WebView에 주입하는 절차와 스크립트는 HANDOFF §3에 있다 |
| macOS/Windows 실기기 | **UNVERIFIED** | Chromium·Node만 측정. WebView 엔진 차이(WebKit/WebView2)는 실기기 확인 필요 |
| XLSX 런타임 패리티 | 범위 밖 | XLSX 엔진은 B 소유. `RuntimeAdapter` 계약은 포맷 무관이라 B가 같은 방식으로 붙일 수 있다(G04는 WO-0006A) |
| MCP 서버 프레임워크 | 미구현(의도) | R2.0(MCPilot0001) 범위. 도구 기술자·호출 경로만 고정 |
| 대용량 문서 패리티 | 미측정 | 시나리오는 복합 픽스처(PPTX 61파트·DOCX 23파트). 수십 MB 문서는 미측정 |
| `transaction.begin` 값의 결정성 | 수정·검증 | 문서 단위 카운터로 고쳤으나, **같은 세션에서** 두 번째 트랜잭션은 여전히 `:2`다(의도 — 같은 문서의 서로 다른 트랜잭션) |
| CLI `tools` 대용량 출력 | 수정·검증 | `process.exit()`가 파이프 버퍼를 자르던 문제를 `exitCode` 설정으로 고쳤다(250KB+ JSON) |

## 10. Gate A5 판정

| Gate 항목 | 판정 | 증거 |
| --- | --- | --- |
| Browser Runtime PASS | **PASS** | Chromium 페이지·Web Worker에서 4시나리오 실행, export 해시 4런타임 동일 |
| Node.js Runtime PASS | **PASS** | `adapters/node` + CLI 20명령, 455 테스트 |
| Headless Function Execution PASS | **PASS** | `invokeFunction`/`runHeadlessPlan` 테스트 4건 + CLI `exec` |
| Function Schema Export PASS | **PASS** | manifest 74함수 전수 물질화·`validate` PASS·부정 통제 실패 확인 |
| Browser / Node Execution Parity PASS | **PASS** | 4런타임 × 4시나리오 16비교, 차이 0 (`evidence/parity.json`) |
| Runtime Error Contract PASS | **PASS** | `RUNTIME_*` 7종 분리, 파일 오류·컨테이너 오류·엔진 오류 구분 테스트 |
| B의 Desktop WebView 통합 검증 지원 완료 | **지원 완료(실행 미검증)** | 번들·시나리오·하네스·절차를 HANDOFF §3에 인계. 실제 실행은 B/PO 환경 |
