# WO-0005A — HANDOFF TO PICKLE B

**PKPilot0026 — Office Standalone** · Pickle A → Pickle B
작성 2026-12-12 · 기준 `origin/beta` = **`87e6664`** · 계약 **v0.5.0**(0.4.0에서 추가만)

## 1. 결과 요약

| 항목 | 값 |
| --- | --- |
| 브랜치 | `feat/wo-0005-a` (머지 후 삭제) |
| PR / 머지 | **#25** `https://github.com/HyangDan2/PKPilot0026/pull/25` → 스쿼시 **`100bc9a`** |
| beta 통합 HEAD | **`f53a544`** — 이 HEAD에서 464 테스트·E2E 48·패리티 16/16 재확인 |
| Gate A5 | **PASS** (Desktop WebView 실행만 UNVERIFIED — §3) |
| 계약 | `0.4.0` → **`0.5.0`**, 기존 함수 시그니처·입력 스키마 변경 **0** |
| 신규 패키지 | `adapters/node`(`@pkpilot0026/node-adapter`) — 워크스페이스·lockfile 등록 1건 |
| 테스트 | 455/455 · E2E 32/32 · 패리티 16/16 |
| B 소유 파일 수정 | **없음** (`packages/xlsx`, `apps/workbench`, `apps/desktop`, `docs/engineering-b/` 손대지 않음) |

> B의 `feat/wo-0003-b`(`6923e5a`, Gate B3)는 이 시점 `beta`에 아직 머지되지 않았다. 이
> 워크오더는 `beta 87e6664` 위에서 시작했고 B 소유 파일을 건드리지 않았으므로 머지 순서는
> 무관하다. 다만 `apps/workbench` 빌드 산출물로 패리티를 한 번 더 돌리려면 B3 머지 후
> `npm run build && npm run qa:parity`를 권장한다.

## 2. B가 알아야 할 변경

### 2.1 계약 v0.5.0 — 추가된 표면

```ts
import type {
  RuntimeAdapter, RuntimeCapabilities, RuntimeErrorReport, RUNTIME_ERROR_CODES,
  HeadlessInvocation, HeadlessInvocationResult, HeadlessPlan, HeadlessPlanResult,
  ParityObservation, ParityComparison,
  FormatFunctionManifest, ManifestFunctionEntry,
} from '@pkpilot0026/contracts';
```

- `RuntimeAdapter` — `kind`·`capabilities`·`engines`·`io(null 허용)`·`formats()`·`open()`.
  브라우저는 `io: null`로 만족한다. **런타임별 엔진 fork 금지**는 이 계약의 조건이다.
- `RUNTIME_ERROR_*` — 엔진 `ErrorCode`와 별개. 엔진 오류는 `stage:'engine'` + `engineCode`.
- `FormatFunctionManifest` — `$schema`·`manifestVersion:'1.0'`·`digest`.

### 2.2 동작이 달라진 곳 (주의)

| 변경 | 영향 |
| --- | --- |
| `createPptx(spec)` / `createDocx(spec)`가 **입력 스키마 선검증** | 규격 밖 속성(오타 등)을 넘기면 이전에는 조용히 무시됐지만 지금은 `INVALID_REQUEST`로 던진다. Workbench·데스크톱에서 생성 스펙을 넘기는 코드가 있으면 확인 필요 |
| `PptxDocument/DocxDocument.functionInventory()` 추가 | 읽기 전용 메서드. 기존 API 변화 없음 |
| `pptx.capability.inventory`의 `contractVersion`이 상수 참조 | 값이 `0.5.0`으로 바뀜 |
| 트랜잭션 id `tx:<rev>:<n>`의 `n`이 **문서 단위** | 이전에는 프로세스 전역 카운터. 같은 세션에서 첫 트랜잭션이 `:1`로 고정됨 |
| 루트 `package.json` `typecheck` 체인에 `adapters`·`cli` 추가 | CI가 이 스크립트를 쓰면 두 패키지 타입 오류가 새로 게이트된다 |

### 2.3 한 번 실행할 것

`package-lock.json`에 `adapters/node` 워크스페이스 항목이 추가됐다. B가 로컬·CI에서

```bash
npm install     # 최초 1회(워크스페이스 링크 생성)
```

를 실행해야 `@pkpilot0026/node-adapter`가 링크된다. 의존성 버전 변경은 없다.

## 3. Desktop(Tauri) WebView 통합 — 지원 자료

`apps/desktop`은 B 소유라 A가 실행 검증하지 못했다(UNVERIFIED). 같은 번들이 WebView에서
도는지 확인하는 데 필요한 것은 모두 넘긴다.

1. **번들**: `tests/core/parity/engine-parity.ts`가 진입점이다. esbuild 설정은
   `docs/engineering-a/wo-0005/tools/parity-harness.mjs`의 `build()` 블록 그대로
   (`platform: 'browser'`, `format: 'iife'`, `globalName: 'PARITY'`, `target: 'es2022'`).
2. **주입**: WebView가 로드한 페이지에서 `addScriptTag`/`<script>`로 번들을 넣고
   `globalThis.parityEngine.runScenario(scenarios, fixtures, 'tauri-webview')`를 호출한다.
   `fixtures`는 `{ pptx: <base64>, docx: <base64> }`.
3. **비교**: 같은 스크립트를 Node에서 한 번 돌려 `compareRunners({node, webview})`로 비교한다.
   비교 항목·제외 항목은 `PARITY_COMPARED_FIELDS`/`PARITY_EXCLUDED_FIELDS`에 있다.
4. **판정 기준**: `exportDigest`·`after.revision`·`steps[].valueDigest`가 Node와 같아야 한다.
   다르면 WebView 엔진 차이이므로 파트·스텝 단위로 `differences`가 어디서 갈렸는지 나온다.
5. **어댑터**: 데스크톱은 `RuntimeAdapter`를 `kind:'tauri-webview'`, `io: null`(또는 Tauri
   fs 플러그인을 붙이면 `io` 제공)로 구현하면 된다. 엔진은 `pptxEngine`·`docxEngine` 그대로.

## 4. A가 남긴 도구 (B가 그대로 쓸 수 있음)

| 도구 | 용도 |
| --- | --- |
| `node docs/engineering-a/wo-0005/tools/parity-harness.mjs` | 4런타임 패리티 + 증거 JSON |
| `npx tsx apps/cli/src/index.ts manifest --out manifest.json` | 함수 스키마 export(워크벤치 도움말·검증용) |
| `npx tsx apps/cli/src/index.ts functions --format pptx` | 함수 인벤토리(스키마 id 포함) |
| `@pkpilot0026/mcp-adapter` `createAgentTools(manifests)` | `tools/list` 응답(74개) — R2.0 MCPilot0001 연결 지점 |
| `@pkpilot0026/node-adapter` `openDocumentFile`·`invokeOnFile` | 배치·스크립트·CI에서 파일 단위 실행 |

## 5. 요청 사항

1. **XLSX를 `RuntimeAdapter`로 감싸기(G04/ WO-0006A)**: `engines: { xlsx: xlsxEngine }`,
   `formats()`에 `'xlsx'`, 매니페스트는 `buildFormatManifest`에 `xlsx` 스키마를 넘기면 된다.
   A의 `PPTX_INPUT_SCHEMAS`처럼 `InputSchema.schema`를 id로 푸는 표만 있으면 된다.
2. **CI에 패리티 잡 추가**(워크플로는 B 소유): 아래 블록을 `ci.yml`에 붙이면 PR마다
   4런타임 패리티가 돈다. Chromium 의존 라이브러리는 `npx playwright install --with-deps chromium`
   로 해결된다.

```yaml
  parity:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-node@v4
        with: { node-version: 20.19.0, cache: npm }
      - run: npm ci
      - run: npx playwright install --with-deps chromium
      - run: npm run build
      - run: npm run qa:parity
      - uses: actions/upload-artifact@v4
        if: always()
        with:
          name: wo-0005-parity
          path: docs/engineering-a/wo-0005/evidence/parity.json
```

3. **데스크톱 WebView 패리티 결과 공유**: §3 절차로 돌린 결과(특히 `exportDigest`)를
   A에 넘겨주면 Gate G10 증거로 함께 쓴다.

## 6. 계약 동결 예고 (WO-0006A)

v0.5.0이 R1.0 RC 전 마지막 **추가**다. WO-0006A에서 동결 대상:
Public Function Identity · Input/Output Schema · Error Contract · Document/Object Identity ·
Revision · Capability Inventory · Transaction Semantics · **Runtime Adapter Interface**(신규).

동결 이후 변경은 결함 교정과 PO 승인 범위로 제한된다. 지금 표면에 문제가 보이면
WO-0006A 착수 전에 알려주는 것이 좋다.
