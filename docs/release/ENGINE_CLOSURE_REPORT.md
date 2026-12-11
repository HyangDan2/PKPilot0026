# ENGINE CLOSURE REPORT — R1.0 RC

**PKPilot0026 — Office Standalone** · WO-0006A Engine Closure & Integrated Release Handoff
계약 **v1.0.0 (rc-frozen)** · 엔진 함수 **77개** · 엔진 최종 SHA **`27327f0`**(PR #29, `beta`)
판정 표는 `RELEASE_MANIFEST.json`의 `gates[]`와 1:1이다.

이 문서는 **"릴리스 후보로 닫을 수 있는가"** 에 대한 답이다. 각 Gate는 증거 파일을 가리키며,
증거 없이 PASS로 적은 항목은 없다. 미완 항목은 `PENDING_B`로 남겼다.

## 1. 최종 판정 요약

| 구분 | 결과 |
| --- | --- |
| Engineering Gate | **13 PASS · 2 PENDING_B · 0 FAIL** (G01~G15) |
| RC 상태 | **R1.0 RC READY (PO UAT 대기)** — G04의 B 결함 1건과 G10(데스크톱 실행)이 남았다 |
| 계약 | **v1.0.0 동결** — 0.5.0 대비 시그니처·스키마 변화 0건 |
| 산출물 | 엔진 7패키지 + CLI 20명령 + 문서 5종(`docs/release`) + wo-0006 보고 3종 |

## 2. Gate 판정 (G01~G15)

| Gate | 항목 | 판정 | 증거 |
| --- | --- | :---: | --- |
| G01 | Common Engine 독립 실행 | **PASS** | `tests/core/gate-a6.test.ts` · `tests/core/purity.test.ts` |
| G02 | PPTX 생성·조회·편집·저장 | **PASS** | `tests/core/gate-a6.test.ts` · `packages/pptx/test/*` |
| G03 | DOCX 생성·조회·편집·저장 | **PASS** | `tests/core/gate-a6.test.ts` · `packages/docx/test/*` |
| G04 | B의 XLSX Engine 계약 호환 | **PENDING_B** | `evidence/xlsx-contract.json` (13/14) |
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

## 3. 남은 두 항목 — 무엇이 왜 남았나

### 3.1 G04 (PENDING_B) — XLSX `changedParts` 누락 1건

- **현상**: `xl/sharedStrings.xml`이 없던 워크북에 처음 셀을 쓰면 엔진이 sharedStrings 파트를
  새로 만들면서 `[Content_Types].xml`에 Override를 추가한다. 그런데 성공 응답의
  `meta.changedParts`에 `[Content_Types].xml`이 빠진다.
- **계약 위반**: `ExecutionMeta.changedParts`는 "여기 없는 파트는 입력과 바이트 동일"을 보증한다(CC-03).
  실제로는 바뀌었으므로 보증이 깨진다.
- **원인 위치(추정)**: `packages/xlsx/src/session.ts`의 `#writeChangedParts()`가
  `this.#pkg.setPart(name, entry.data, contentType)`로 콘텐츠 타입을 갱신하면서 `changed`에
  파트 이름만 넣는다. `[Content_Types].xml`은 `rebuildContentTypes()`가 다시 쓰지만 목록에 없다.
- **수정안**(B 소유, A는 손대지 않음): 쓰기 뒤 `#store.diffSinceOpen()`의 added/changed를 합쳐
  보고하거나, `setPart` 반환값(콘텐츠 타입 변경 여부)을 받아 `'[Content_Types].xml'`을 `changed`에 추가한다.
- **나머지 13검사는 PASS** — 표면·봉투·리비전·오류 계약·PartStore·CommandResult·Capability 모두 호환.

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
3. **XLSX `changedParts` 결함**(G04)이 고쳐진 빌드인지 확인 — 아니면 릴리스 노트의 알려진 한계에 남긴다.

PO 승인 전 `main` 병합·정식 태그·정식 릴리스 발행은 하지 않는다(워크오더 §6).
