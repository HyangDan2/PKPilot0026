# ENGINE CLOSURE REPORT — R1.0 RC

**PKPilot0026 — Office Standalone** · WO-0006A Engine Closure & Integrated Release Handoff
계약 **v1.0.0 (rc-frozen)** · 엔진 함수 **77개** · 최종 SHA는 `RELEASE_MANIFEST.json` `source{}`(G04 PASS 증빙을 낸 `beta` `13ec086`, B WO-0004B 포함)
판정 표는 `RELEASE_MANIFEST.json`의 `gates[]`와 1:1이다.

이 문서는 **"릴리스 후보로 닫을 수 있는가"** 에 대한 답이다. 각 Gate는 증거 파일을 가리키며,
증거 없이 PASS로 적은 항목은 없다. 미완 항목은 `PENDING_B`로 남겼다.

## 1. 최종 판정 요약

| 구분 | 결과 |
| --- | --- |
| Engineering Gate | **14 PASS · 1 PENDING_B · 0 FAIL** (G01~G15) |
| RC 상태 | **R1.0 RC READY (PO UAT 대기)** — 남은 항목은 G10(데스크톱 실행) 하나다 |
| 계약 | **v1.0.0 동결** — 0.5.0 대비 시그니처·스키마 변화 0건 |
| 산출물 | 엔진 7패키지 + CLI 20명령 + 문서 5종(`docs/release`) + wo-0006 보고 3종 |

## 2. Gate 판정 (G01~G15)

| Gate | 항목 | 판정 | 증거 |
| --- | --- | :---: | --- |
| G01 | Common Engine 독립 실행 | **PASS** | `tests/core/gate-a6.test.ts` · `tests/core/purity.test.ts` |
| G02 | PPTX 생성·조회·편집·저장 | **PASS** | `tests/core/gate-a6.test.ts` · `packages/pptx/test/*` |
| G03 | DOCX 생성·조회·편집·저장 | **PASS** | `tests/core/gate-a6.test.ts` · `packages/docx/test/*` |
| G04 | B의 XLSX Engine 계약 호환 | **PASS** | `evidence/xlsx-contract.json` (14/14) |
| G05 | Document Preservation | **PASS** | `docs/engineering-a/wo-0004/evidence/preservation-metrics.json` (35/35) |
| G06 | Transaction / Revision | **PASS** | `tests/core/gate-a6.test.ts` |
| G07 | Package Integrity | **PASS** | `qa:ooxml` · `tests/core/gate-a6.test.ts` |
| G08 | Browser / Node Parity | **PASS** | `npm run qa:parity` · `docs/engineering-a/wo-0005/evidence/parity.json` (16/16) |
| G09 | Static Workbench Integration | **PASS** | `npm run test:e2e` · `docs/engineering-b/wo-0003/QA_REPORT.md` |
| G10 | Desktop WebView Integration | **PENDING_B** | `docs/engineering-a/wo-0005/HANDOFF_TO_B.md` §3 |
| G11 | Security / Invalid Input | **PASS** | `tests/core/hardening.test.ts` · `tests/core/gate-a6.test.ts` |
| G12 | OSS License Compliance | **PASS** | `docs/release/OSS_LICENSE_REPORT.md` · `evidence/oss-licenses.json` |
| G13 | Full Engine Regression | **PASS** | `evidence/regression.json` |
| G14 | API / Capability / Release Docs | **PASS** | `docs/release/*` 5종 · `docs/engineering-a/wo-0006/*` |
| G15 | Final SHA 및 B 인수 | **PASS** | `RELEASE_MANIFEST.json` `source{}` · `HANDOFF_TO_B.md` |

## 3. 남은 항목 — G10 하나

### 3.1 G04 (종료) — XLSX `changedParts` 누락 1건, B 수정 완료

- **했던 현상**: `xl/sharedStrings.xml`이 없던 워크북에 처음 셀을 쓰면 엔진이 sharedStrings 파트를
  새로 만들면서 `[Content_Types].xml`에 Override를 추가하는데, 성공 응답의 `meta.changedParts`에
  `[Content_Types].xml`이 빠졌다(CC-03 위반 — "여기 없는 파트는 입력과 바이트 동일" 보증이 깨짐).
- **B가 한 일**(WO-0004B, `packages/xlsx/src/session.ts`): `#writeChangedParts()`가 쓰기 전후
  파트 매니페스트를 잡아 `diffManifests()`의 added/changed/removed를 changedParts의 **유일한 원천**으로
  삼도록 바꿐다. 콘텐츠 타입·관계 재작성 같은 부수 변경이 자동으로 포함되고, "아무 파트도 안 바뀜"이면
  빈 배열을 그대로 보고한다(열 때부터의 누적 diff 폴백 제거 — 과다 보고 방지).
- **A 검증**(`beta` `13ec086`): `npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts`
  → **14/14 PASS**. XC-07 상세 `changed=4, 실제=4, 누락=[], rev=sha256:74fbeaadd0c5:9674`,
  `reportedChangedParts`에 `[Content_Types].xml`이 포함됐다. B 회귀 테스트도 2건 있다
  (`packages/xlsx/test/g04-changed-parts.test.ts`).
- **증빙**: `evidence/xlsx-contract.json` · `evidence/gates.json`(G04 `PASS`) ·
  B 보고 `docs/engineering-b/wo-0004/{QA_REPORT,ENGINEERING_REPORT}.md`.
- **테스트 조임**: WO-0006A의 "허용되는 유일한 결함(XC-07)" 예외를 걷어내고, 이제 14검사 중 한 건이라도
  실패하면 G04 테스트가 깨지게 했다(`tests/core/gate-a6.test.ts`).

### 3.2 G10 (PENDING_B) — Tauri WebView 실행

- 엔진은 런타임 무관이고 번들·시나리오·절차는 인계했지만, `apps/desktop`(B 소유) 빌드·실행은
  이 환경에서 불가능하다. 실기기(WebKit/WebView2) 확인은 B/PO 몫이다.

## 4. 동결 이후 변경 금지선

| 대상 | 규칙 |
| --- | --- |
| 공개 함수 시그니처 | 결함 교정 외 변경 금지 |
| 입력·출력 스키마 필수 필드 | 변경·삭제는 PO 승인 |
| 오류 코드 의미 | 변경·삭제 금지(추가는 가능) |
| 리비전 형식 | `sha256:<12hex>:<byteLength>` 고정 |
| RuntimeAdapter | 비호환 변경은 PO 승인 |

동결 기록은 코드에 있다 — `packages/contracts/src/freeze.ts`(`CONTRACT_FREEZE`·`CONTRACT_FROZEN_AREAS`).

## 5. PO UAT로 넘기는 것

1. **정적 Workbench**(https://hyangdan2.github.io/PKPilot0026/)에서 실제 업무 문서 3종(PPTX·DOCX·XLSX)을
   열고 편집·내보내기 — `docs/engineering-a/wo-0006/QA_REPORT.md` §6의 시나리오.
2. **데스크톱**(B 패키징)에서 같은 시나리오 — G10.
3. **XLSX 계약 호환**(G04)이 이 빌드에서도 유지되는지 — `npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts`가
   14/14 PASS를 내야 한다(셀 편집 응답의 `changedParts`가 실제 변경 파트와 같아야 함).

PO 승인 전 `main` 병합·정식 태그·정식 릴리스 발행은 하지 않는다(워크오더 §6).
