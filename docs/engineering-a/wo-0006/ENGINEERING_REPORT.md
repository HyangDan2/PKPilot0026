# WO-0006A — ENGINEERING REPORT

**PKPilot0026 — Office Standalone** · Core & Document Engineering / Pickle A
작성 2026-12-12 · 분기 기준 `origin/beta` = **`b7dd229`** (B의 WO-0003B 통합 완료 지점)
브랜치 `feat/wo-0006-a` → PR **#29** → `beta` 스쿼시 머지 **`27327f0`** (2026-12-11T18:33Z)
**2026-12-12 후속:** B의 WO-0004B(`beta` `13ec086`)가 XC-07을 고쳐 **G04를 PASS로 승격**하고
릴리스 문서 생성기를 재실행했다. 이 FAQ의 G04 관련 수치·판정은 그 지점의 것이다.
범위: **WO-0006A — Engine Closure & Integrated Release Handoff (A601~A610, Gate G01~G15)**

## 1. 요약

| 항목 | 결과 |
| --- | --- |
| 공용 계약 | **v0.5.0 → v1.0.0 (동결)** — 0.5.0 대비 시그니처·스키마 변화 **0건**, `freeze.ts`만 추가 |
| 함수 인벤토리 | **77개** (PPTX 40 · DOCX 34 · XLSX 3) · manifest 2종 `valid` · digest `4c99e71f…`·`e09f7a7e…` |
| Capability Matrix | 생성기 산출물 [`docs/release/CAPABILITY_MATRIX.md`](../../release/CAPABILITY_MATRIX.md) — 77행 + 능력·미지원·오류·런타임·적합성 13검사 |
| 회귀 | **527/527**(47파일) · typecheck·build·E2E **108/108** · 보존 35/35 · OOXML 48+1 · 패리티 16/16 |
| G04 XLSX 계약 | **PASS** — 14검사 전건 PASS. XC-07은 B가 WO-0004B에서 수정(쓰기 전후 매니페스트 diff) |
| OSS 라이선스 | 웹 배포물 34개 **전부 퍼미시브** · 차단 0 · Node 전용 1건 미확인(buffers, 배포물 미포함) |
| B 통합 결함 교정 | 배치 `conflictScope:'part'`가 정상 `slide.add` 2건을 막던 문제 **수정**(A610) |
| Gate | **14 PASS · 1 PENDING_B** (남은 것은 G10 데스크톱 실행 하나) |

핵심 결론: 엔진은 **동결 가능한 상태**다. 계약 1.0.0은 0.5.0과 호환되고, 77함수 전부가
자기 스키마·증거·보존 등급을 갖는다. WO-0006A가 B에 넘긴 G04 결함은 B의 WO-0004B에서 닫혔고
(14/14, changedParts에 `[Content_Types].xml` 포함), 남은 것은 Desktop WebView 실행(G10) 하나다.

## 2. A601 — Final Function Inventory

| 포맷 | 함수 | manifest digest | 검증 |
| --- | ---: | --- | --- |
| PPTX | 40 | `4c99e71f49547da690446c0949c832610af1f74978e6269f84267f2739ec4e70` | `validatePptxManifest()` 위반 0 |
| DOCX | 34 | `e09f7a7e321b369737da08eb00d1a4d7c85f6c69149e2c77006b836382f23d2f` | `validateDocxManifest()` 위반 0 |
| XLSX(B) | 3 | — (B는 manifest 미보유) | 표면만 G04에서 검증 |
| **합계** | **77** | | |

- 모든 함수가 `input.schemaId`(`<id>/input@1`)를 실제 스키마 객체로 물질화한다. 출력은 값 스키마가
  있는 함수만 세분화되고 나머지는 `ExecutionResult` 봉투 스키마를 쓴다(계약 허용 형태).
- `creates:true` 2건(생성 함수)은 `outputKind:'document-bytes'`, 나머지는 `execution-result`.
- **digest가 0.5.0 시점과 달라진 이유**: manifest digest는 `contractVersion`을 포함한 정규 JSON의
  sha256이다. 계약 버전을 1.0.0으로 올리면서 값이 바뀌었다(구: PPTX `51987a54…` · DOCX `4a600f2e…`).
  함수 구성·스키마는 그대로이므로 **digest 변화 자체가 계약 변경은 아니다** — 릴리스 매니페스트에
  새 값을 고정했다.
- 인벤토리 원문: [`evidence/inventory.json`](./evidence/inventory.json) (함수별 스키마 id·오류 코드·
  보존 등급·증거 경로·능력·런타임 어댑터·적합성 검사).

## 3. A602 — Capability Matrix

`docs/release/CAPABILITY_MATRIX.md`는 **손으로 쓰지 않는다**. `build-release-docs.ts`가
manifest·capability·오류 계약에서 생성하고, `tests/core/gate-a6.test.ts`가 문서의 77개 함수 id와
수치를 실제 manifest와 대조한다. 표가 코드와 갈라질 수 없게 만든 것이 이 Gate의 요점이다.

| 포맷 | 보존 등급 | 멱등 | 미지원 정책 |
| --- | --- | :---: | --- |
| PPTX | `byte-preserving` | 예 | `preserve-and-report` (차트 임베디드 워크북 동기화·조건부 서식 등) |
| DOCX | `byte-preserving` | 예 | `preserve-and-report` (TOC 필드·각주 참조 등) |
| XLSX | `part-preserving` | 예(바이트) | `preserve-and-report` (편집한 시트 파트의 조건부 서식·데이터 유효성) |

## 4. A604 — Common Contract Freeze

동결은 문서가 아니라 **코드**에 있다: [`packages/contracts/src/freeze.ts`](../../../packages/contracts/src/freeze.ts).

```ts
export const CONTRACT_VERSION = '1.0.0';
export const CONTRACT_FREEZE = { version, status: 'rc-frozen', releaseCandidate: 'R1.0-RC1', frozenAt: '2026-12-11', areas, changePolicy };
```

- 동결 영역 10개(워크오더 §7): 함수 정체성 · 입출력 스키마 · 오류 계약 · 문서 정체성 · 객체 정체성 ·
  리비전 계약 · Capability 인벤토리 · 트랜잭션 의미 · **런타임 어댑터 인터페이스**.
- 영역마다 정본 파일을 지정했다(`CONTRACT_FROZEN_SOURCES`) — 리뷰에서 "어디를 봐야 하는지"가 고정된다.
- 동결 이후 허용/PO 승인 범위를 문장으로 고정했다(`POST_FREEZE_CHANGE_POLICY`).
- **비호환 변경 0건**: 0.5.0 → 1.0.0에서 바뀐 것은 `CONTRACT_VERSION` 상수와 `freeze.ts`뿐이다.
  기존 함수 시그니처·입력 스키마·오류 코드 의미는 그대로이고, 테스트 4파일의 버전 단언만 1.0.0으로 갱신했다.

## 5. A603 — Full Engine Regression

| 검사 | 명령 | 결과 |
| --- | --- | --- |
| 단위·통합 | `npm test` | **527/527 PASS** (47파일) — WO-0006A 신규 34건 + B WO-0004B 추가분 |
| 타입 | `npm run typecheck` | **PASS** (packages · xlsx-node · workbench · adapters · cli) |
| 빌드 | `npm run build` | **PASS** (Workbench) |
| E2E | `npm run test:e2e` | **108/108 PASS** |
| 보존 계측 | `npm run qa:preservation` | **35/35** (No-op 바이트 100%, 비대상 파트 변경 0) |
| OOXML 오라클 | `npm run qa:ooxml` | **긍정 48 + 부정 1 PASS** |
| 런타임 패리티 | `npm run qa:parity` | **4런타임 × 4시나리오, 차이 0** (번들 587,363B, Node 빌트인 0) |
| G04 | `tsx tools/xlsx-contract-report.ts` | **14/14 PASS** — XC-07 B 수정 후 전건 |

실행 기록·수치·소요 시간: [`evidence/regression.json`](./evidence/regression.json).
재실행: `node docs/engineering-a/wo-0006/tools/run-release-qa.mjs`.

## 6. A605 — OSS License Report

`docs/release/OSS_LICENSE_REPORT.md` · [`evidence/oss-licenses.json`](./evidence/oss-licenses.json).

- 런타임 의존성 **200개**(dev 4개 제외). 두 채널로 나눠 판정한다:
  - **웹 배포물 경로 34개 — 전부 퍼미시브(MIT/ISC/Apache-2.0/BSD/Unlicense)**. 차단 0.
  - **Node 전용 ExcelJS 코덱 경로 166개** — 그중 `buffers@0.1.1`은 license 메타데이터도,
    정상 LICENSE 파일도, 업스트림 저장소도 없다(404). **배포물에는 들어가지 않는다** — 정적
    Workbench 소스 11개가 가리키는 OSS 14종에 `exceljs`·`unzipper`가 없음을 기계적으로 확인했다.
- 라이선스 식은 SPDX 규칙으로 판정한다(`A OR B` = 유리한 쪽, `A AND B` = 강한 쪽).
  `jszip`(MIT OR GPL-3.0-or-later)은 MIT, `pako`(MIT AND Zlib)는 둘 다 퍼미시브로 처리했다.
- B 조치: ExcelJS 드라이버에서 `unzipper` 의존을 걷어내거나 라이선스가 확인된 경로로 바꾼다.

## 7. A606 — Engine API Manual

`docs/release/ENGINE_API.md` — 8개 절(엔트리 포인트·생명주기·정체성/리비전/참조·오류 계약·
트랜잭션/배치/Undo·능력/manifest/런타임 어댑터/CLI/Agent·호환성/한계). Workbench·Desktop·CLI·Agent
소비자가 계약만 보고 붙일 수 있게 썼고, 내부 구현은 이 보고서로 분리했다.

## 8. A608 — Final Engine SHA

| 항목 | 값 |
| --- | --- |
| 엔진 최종 SHA (`beta`) | [`evidence/final-sha.json`](./evidence/final-sha.json)의 `commit` = `RELEASE_MANIFEST.json` `source.commit` |
| G04 재판정 기준 헤드 | **`13ec086`** — B WO-0004B(XC-07 수정 `469c814`) 포함 |
| PR · 머지 방식 | WO-0006A PR #29 (squash) · G04 PASS 반영 PR은 `source.pr`에 기록 |
| 분기 기준 | `b7dd229a68ee0175e6d4171a00eb341ac6df45bc` |
| 증빙 실행 커밋 | `docs/engineering-a/wo-0006/evidence/regression.json`의 `head` (문서 후속 커밋) |

절차: 브랜치 검증 → PR #29 CI(Node 20·24 test, E2E, schema oracle) 통과 → 스쿼시 머지 → 머지 커밋에서
회귀를 한 번 더 실행해 `regression.json`을 갱신하고, `evidence/final-sha.json`에 머지 SHA를 적어
`RELEASE_MANIFEST.json`을 다시 생성했다. 매니페스트 검사는 `PENDING*` 또는 40hex만 허용하므로
거짓 SHA가 들어갈 자리가 없다.

## 9. A609/A610 — B 인계와 통합 결함 교정

### 9.1 A610 — 배치 `conflictScope:'part'`가 정상 추가를 막던 결함 (수정 완료)

B의 `docs/engineering-b/wo-0003/HANDOFF_TO_A.md` §2 보고:

> `pptx.slide.add` 두 번처럼 같은 파트를 순차로 만지는 정상 작업이 `'part'`에서는 `BATCH_CONFLICT`로 막힌다.

- **원인**: `packages/pptx/src/document.ts`의 `batchKeys()`가 `part` 범위에서 `slide.add`·`slide.duplicate`
  에게 `part:ppt/presentation.xml` 키를 주었다. 두 추가가 같은 키를 갖고 충돌로 판정됐다.
- **판정 기준**: 충돌은 두 명령이 **같은 기존 파트의 상태**를 건드릴 때다. 생성 연산은 새 파트를
  만들고 `sldIdLst`에 덧붙이기만 하며, 두 추가는 순서가 바뀌어도 결과가 같다(주소 무효화 없음).
- **수정**: `part` 범위에서 `slide.add`·`slide.duplicate`는 충돌 키를 갖지 않는다. 삭제·이동은
  기존 인덱스 주소를 무효화하므로 파트 키를 그대로 유지한다.
- **계약 변경 없음**: `conflictScope` 필드·기본값(`'object'`)·타입 그대로. 스키마는 원래
  `operations`만 필수라 엔진 기본값 `'object'`가 이미 동작한다.
- **검증**: `tests/core/gate-a6.test.ts` — `part`에서 추가 2건 커밋(5→7장), 같은 인덱스 삭제 2건은
  여전히 `BATCH_CONFLICT`, `conflictScope` 생략 시 `object` 동작, `results[i]` = `operations[i]`.

### 9.2 G04 — XLSX `changedParts` 누락 (B가 수정, 종료)

`evidence/xlsx-contract.json`의 XC-07. B가 WO-0004B에서 `packages/xlsx/src/session.ts`의
`#writeChangedParts()`를 "쓰기 전후 파트 매니페스트 diff" 기반으로 바꿔 해결했다(콘텐츠 타입·관계
재작성 같은 부수 변경이 자동 포함). A 검증: **14/14 PASS**, `changed=4, 실제=4, 누락=[]`.
`gates.json` G04는 `PASS`로, `tests/core/gate-a6.test.ts`는 14검사 전건 단언으로 조였다.
B 보고: `docs/engineering-b/wo-0004/{QA_REPORT,ENGINEERING_REPORT}.md`.

### 9.3 A609 — 인계물

`HANDOFF_TO_B.md`에 B가 할 일(§3.1 XLSX 수정, §3.2 Desktop 검증, §3.3 릴리스 문서 공유, §3.4 인수 체크리스트)을
명령 단위로 적었다.

## 10. 구현 파일

| 파일 | 변경 |
| --- | --- |
| `packages/contracts/src/freeze.ts` | **신규** — 동결 영역 10·정본 소스·변경 정책·`CONTRACT_FREEZE` |
| `packages/contracts/src/format.ts` | `CONTRACT_VERSION` `1.0.0`(동결) + 버전 이력 주석 |
| `packages/contracts/src/index.ts` | `freeze.js` export |
| `packages/contracts/src/result.ts` | `BatchResult.results` 순서 보장 문구, `conflictScope` 기본값 명시 |
| `packages/pptx/src/document.ts` | `batchKeys()` — `part` 범위에서 append-only 생성 연산 제외(A610) |
| `packages/core/src/batch.ts` | 충돌 판정 예외 주석(계약 근거) |
| `tests/support/xlsx-contract.ts` | **신규** — G04 계약 관측 14검사(테스트·증빙 공용) |
| `tests/core/gate-a6.test.ts` | **신규** — Gate A6 34건 |
| `tests/core/{gate-a2,gate-a3,contract,cli}.test.ts` | 계약 버전 단언 1.0.0 |
| `docs/engineering-a/wo-0006/tools/build-release-docs.ts` | **신규** — inventory·CAPABILITY_MATRIX·RELEASE_MANIFEST 생성 |
| `docs/engineering-a/wo-0006/tools/oss-license-report.mjs` | **신규** — 런타임 의존성 라이선스 판정(채널 분리) |
| `docs/engineering-a/wo-0006/tools/run-release-qa.mjs` | **신규** — 회귀 8종 실행·증빙 |
| `docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts` | **신규** — G04 증빙 |
| `docs/release/{ENGINE_API,CAPABILITY_MATRIX,OSS_LICENSE_REPORT,ENGINE_CLOSURE_REPORT,RELEASE_MANIFEST}` | **신규** — 릴리스 문서 5종 |
| `docs/engineering-a/wo-0006/{ENGINEERING_REPORT,QA_REPORT,HANDOFF_TO_B}.md` | **신규** |
| `docs/engineering-a/wo-0004/evidence/preservation-metrics.json` · `wo-0005/evidence/parity.json` | 재계측(수치 갱신) |

## 11. 한계와 UNVERIFIED

| 항목 | 상태 | 설명 |
| --- | --- | --- |
| XLSX `changedParts` 정확성 | **PASS** | G04 XC-07. B의 WO-0004B 수정 후 14/14 (2026-12-12) |
| Tauri WebView 실행(맥/윈도) | **PENDING_B** | `apps/desktop` 빌드·실행은 B/PO 환경. 엔진은 런타임 무관 |
| XLSX 함수 manifest | 범위 밖 | B 엔진은 manifest를 내지 않는다. R2.0 후보 |
| `buffers@0.1.1` 라이선스 | 미확인 | Node 전용 경로. 배포물 미포함 확인. B 정리 항목 |
| 대용량(수십 MB) 문서 | 미측정 | 시간·메모리 특성은 이번 Gate에서 재지 않았다 |
| MCP 서버 | R2.0 | 도구 기술자·호출 경로만 고정 |
| 실제 업무 문서 UAT | **UNVERIFIED** | PO UAT 항목(§QA_REPORT §6 시나리오) |

## 12. Gate A6 판정

| Gate | 판정 | 증거 |
| --- | --- | --- |
| G01 엔진 독립 실행 | **PASS** | `tests/core/gate-a6.test.ts` · `purity.test.ts` |
| G02 PPTX 왕복 | **PASS** | `tests/core/gate-a6.test.ts` |
| G03 DOCX 왕복 | **PASS** | `tests/core/gate-a6.test.ts` |
| G04 XLSX 계약 호환 | **PASS** | `evidence/xlsx-contract.json` (14/14) |
| G05 보존 | **PASS** | `preservation-metrics.json` (35/35) |
| G06 트랜잭션·리비전 | **PASS** | `tests/core/gate-a6.test.ts` |
| G07 무결성 | **PASS** | `qa:ooxml` · `tests/core/gate-a6.test.ts` |
| G08 패리티 | **PASS** | `qa:parity` (16/16, 차이 0) |
| G09 정적 Workbench | **PASS** | `npm run test:e2e` (108/108) |
| G10 Desktop WebView | **PENDING_B** | 인계 절차만 |
| G11 보안 | **PASS** | `hardening.test.ts` · `tests/core/gate-a6.test.ts` |
| G12 라이선스 | **PASS** | `OSS_LICENSE_REPORT.md` |
| G13 전체 회귀 | **PASS** | `evidence/regression.json` |
| G14 문서 | **PASS** | `docs/release/*` 5종 |
| G15 최종 SHA·인수 | **PASS** | `RELEASE_MANIFEST.json` `source{}` |
