# WO-0005A — QA REPORT

**PKPilot0026 — Office Standalone** · Core & Document Engineering / Pickle A
작성 2026-12-12 · 기준 `origin/beta` = `87e6664` · 계약 `v0.5.0`
PR **#25** → 스쿼시 머지 **`100bc9a`** · beta 통합 HEAD **`f53a544`**

## 1. 실행 결과

| 검사 | 명령 | 결과 |
| --- | --- | --- |
| 단위·통합 테스트 | `npm test` | **455/455 PASS** (41파일) |
| 타입 검사 | `npm run typecheck` | **PASS** (packages·xlsx-node·workbench·adapters·cli) |
| 빌드 | `npm run build` | **PASS** (Workbench, 1.38s) |
| 브라우저 E2E | `npm run test:e2e` | **32/32 PASS** (23.3s) |
| 런타임 패리티 | `npm run qa:parity` | **PASS** — 4런타임 × 4시나리오, 차이 0 |
| **beta 통합 재검증** (`f53a544`) | 위 5종 재실행 | **464/464 · typecheck PASS · build PASS · E2E 48/48 · 패리티 16/16** |
| 패키지 경계 | `tests/core/purity.test.ts` | **PASS** — `packages/*`에 DOM/Node 전역 0 |
| 보존 회귀 (WO-0004A) | `npm test` 내 하드닝 25건 | **PASS** (회귀 없음) |

패리티 증거: [`evidence/parity.json`](./evidence/parity.json) — 실행 시각·번들 크기·4런타임
관측값 전문·비교 결과.

## 2. 신규 테스트 인벤토리 (25건)

### Gate A5 (`tests/core/gate-a5.test.ts`) — 19건

| 영역 | 건수 | 확인 내용 |
| --- | --- | --- |
| A504 manifest | 4 | 카탈로그 일치·물질화 누락 0·생성 함수 outputKind·digest 재현성 및 부정 통제 실패 |
| A504 엔진 정합 | 2 | `functionInventory()`의 schema id·스키마 **객체 동일성**, 74함수 표본 전수에서 export 스키마 거부 ↔ 엔진 거부 일치 |
| A502 headless | 4 | 계획 실행·단계별 changedParts·stopOnFailure·no-op export·valueDigest 시간 무관 |
| A503 패리티 | 3 | 같은 프로세스 2회 결정론, 별도 프로세스(`node --import tsx`)와 동일, 비교 필드·제외 필드 |
| A506 오류 계약 | 4 | 런타임/엔진 코드 분리, 파일·컨테이너 오류 매핑, pptx·docx 동일 코드, 어댑터 능력 |
| Agent/MCP | 2 | 도구 74개 생성·쓰기/조회 분류·digest, 도구 호출 = headless 결과, 미정의 도구 거부 |

### CLI (`tests/core/cli.test.ts`) — 6건 추가 (총 22건)

`functions`(40함수·schema id·outputKind) · `manifest --out`(digest·양 포맷 검증 PASS) ·
`schema`(유효/위반 요청) · `export`(no-op 바이트 동일) · `tools`(74개·domestic 분류) ·
사용법 오류(`CLI_USAGE`·종료 64).

## 3. Gate A5 매트릭스

| Gate | 요구 | 실측 | 판정 |
| --- | --- | --- | --- |
| Browser Runtime | 브라우저에서 엔진 실행 | Chromium 페이지·Web Worker, 4시나리오 | **PASS** |
| Node.js Runtime | Node에서 엔진 실행 | `adapters/node` + CLI 20명령 | **PASS** |
| Headless Function Execution | 파일 없이/있이 함수 실행 | `runHeadlessPlan` 4건 + CLI `exec` | **PASS** |
| Function Schema Export | 기계 가독 스키마 export | 74함수, manifest 2종 valid | **PASS** |
| Browser/Node Parity | 동일 입력 → 동일 출력 | 16비교 차이 0, export 해시 동일 | **PASS** |
| Runtime Error Contract | 런타임 오류 계약 | `RUNTIME_*` 7종, 엔진 코드와 분리 | **PASS** |
| Desktop WebView 지원 | B 통합 지원 | 절차·번들·하네스 인계(HANDOFF §3), 실행 **UNVERIFIED** | 지원 완료 / 실행 미검증 |

## 4. 패리티 실측

| 런타임 | pptx 사이클 export | pptx 오류 export | docx 사이클 export | docx 오류 export |
| --- | --- | --- | --- | --- |
| Node | `14b0fc78bb33b888…` | `fadf6cc411ea3800…` | `fe5878d7c4733c8b…` | `9b68a49caf8633e4…` |
| Chromium 페이지 | 동일 | 동일 | 동일 | 동일 |
| Chromium Worker | 동일 | 동일 | 동일 | 동일 |
| Workbench 페이지 | 동일 | 동일 | 동일 | 동일 |

- 오류 시나리오 export = 원본 해시 → **실패가 문서를 바꾸지 않는다**는 계약이 런타임 간 동일.
- 비교 필드 17개(§ENGINEERING_REPORT 5.2), 제외 필드 `runner`·`runtimeCapabilities`·
  `nonDeterministic`(실행 시간·ZIP 타임스탬프).
- 번들: 587,381 bytes, Node 빌트인 **0개**.

## 5. 표면별 실측

| 표면 | 값 | 근거 |
| --- | --- | --- |
| PPTX manifest | 40함수 · digest `51987a54…415e3` | `validatePptxManifest().ok === true` |
| DOCX manifest | 34함수 · digest `4a600f2e…81bf9` | `validateDocxManifest().ok === true` |
| 입력 스키마 물질화 | 40/40, 34/34 | 테스트 "물질화 누락 0" |
| 출력 값 스키마 세분화 | PPTX 5 · DOCX 2, 나머지는 봉투 | manifest `output.materialized` |
| Agent 도구 | 74 | `tools`·`toolListJson` digest `ec221bba…` |
| CLI 명령 | 20 | `README.md`·`USAGE` |

## 6. 결함·수정 이력

| # | 결함 | 발견 | 수정 | 회귀 |
| --- | --- | --- | --- | --- |
| 1 | 트랜잭션 id가 모듈 전역 카운터에 의존 → 같은 문서·같은 순서에도 프로세스 이력에 따라 값이 달라짐(런타임 패리티 위반) | `gate-a5` 결정론 테스트(2회 실행 비교) | `TransactionManager` 문서 단위 카운터 | 455 테스트·E2E 32건 그대로 통과 |
| 2 | CLI가 250KB+ JSON 출력 시 `process.exit()`로 파이프 버퍼를 잘라 JSON 파싱 실패 | `tools` 테스트 | `process.exitCode` 설정으로 변경(플러시 대기) | CLI 22건 통과 |
| 3 | 생성 함수 2건의 입력 스키마가 카탈로그 id만 있고 실제 스키마가 없어 export 불가 | manifest 물질화 검사 | `PPTX/DOCX_CREATE_INPUT_SCHEMA` 추가 + 생성 경로 선검증 | 생성 테스트·CLI create 통과 |
| 4 | 배치 결과(run 내 `meta.durationMs`) 때문에 값 다이제스트가 런타임마다 달랐음 | 패리티 하네스 1차 실행(3 mismatch) | `digestStable`(실행 시간 키 제외) 도입, 계약 §비결정 분리 | 16/16 동일 |

## 7. 재현 명령

```bash
npm ci
npm test                     # 455/455
npm run typecheck            # packages·xlsx·workbench·adapters·cli
npm run build && npm run test:e2e   # 32/32
npm run qa:parity            # 4런타임 패리티 → docs/engineering-a/wo-0005/evidence/parity.json
```

`qa:parity`는 Chromium이 필요하다(Linux에서 시스템 라이브러리 부재 시 `LD_LIBRARY_PATH`에
Playwright 의존 라이브러리를 지정). 실행 불가 환경이면 `gate-a5.test.ts`의 Node↔프로세스
패리티(브라우저 제외)까지는 항상 돈다.

## 8. 미검증 항목 (PASS로 간주하지 않음)

| 항목 | 상태 | 사유 |
| --- | --- | --- |
| Tauri WebView 실행 | **NOT RUN** | `apps/desktop`(B 소유) 빌드 환경 없음. 절차만 인계 |
| macOS/Windows 실기기 | **NOT RUN** | Linux Chromium·Node만 |
| WebKit/WebView2 엔진 차이 | **NOT RUN** | Chromium 계열만 측정 |
| XLSX 엔진 패리티 | **NOT RUN** | B 소유·WO-0006A(G04) |
| 대용량(수십 MB) 문서 | **NOT RUN** | 복합 픽스처(61·23파트)만 |
| MCP 서버 프레임워크 동작 | **NOT RUN** | R2.0 범위(도구 기술자·호출 계약만 고정) |
