# WO-0003A — Advanced Object Control & Transaction · ENGINEERING REPORT

**PKPilot0026 — Office Standalone** · Pickle A: Core & Document Engineering
작성 2026-12-12 · 상태 **Gate A3 PASS** · 계약 `v0.4.0`

| 항목 | 값 |
| --- | --- |
| Baseline (`origin/beta`) | `6de87893ecdb4d791d157713305c12177e863e27` (WO-0002A Gate A2 + 문서 PR #12) |
| 작업 브랜치 | `feat/wo-0003-a` (`6de8789`와 동일 트리에서 분기) |
| **Final SHA (`beta`)** | **`2c5930a`** (코드 PR #16 `676ce1d` + 하드닝 PR #19 `2c5930a` 스쿼시 머지 · 문서 PR #18/#20) |
| 병합 대상 | `beta` (PR #16·#19 — https://github.com/HyangDan2/PKPilot0026/pull/16 · /pull/19) · `main`은 PO 승인 전 불변 |
| 테스트 | **395/395 PASS** (38 파일, 최종 `beta` = A 352 + B 43) — WO-0003A 신규 **54건** |
| 타입체크 | `typecheck:packages` · `typecheck:node` · `typecheck:apps` · CLI PASS |
| 워크벤치 빌드 | PASS (`index 398.27 kB / gzip 128.60 kB` 기준 청크 유지) |
| E2E (B 소유 스모크) | **18/18 PASS** (Chromium 160, 컨테이너 라이브러리 경로 주입) |
| 스키마 오라클 | **6/6 valid** — 픽스처 4종 + WO-0003A 편집 산출물 2종 (ooxml-validate 0.0.5) |

---

## 1. 결과 요약

1. **PPTX 마스터/레이아웃/테마 보존 + placeholder 처리(A301)** — `pptx.layout.inspect`가 마스터·레이아웃·
   테마와 placeholder(타입·idx·이름·원단위 좌표)를 보고하고, `pptx.slide.add`의
   `materializePlaceholders: true`가 레이아웃 placeholder 도형을 **원문 그대로 복제**(새 `p:cNvPr@id`,
   텍스트만 비움, 제목은 채움)해 슬라이드에 만든다. 마스터·레이아웃·테마 파트는 한 바이트도 쓰지 않는다.
2. **차트/임베디드 데이터 제어·분리(A302)** — `pptx.chart.inspect`가 차트 종류·제목·시리즈
   (이름/범주/값/수식/포맷)와 임베디드 워크북 파트를 보고하고, `pptx.chart.setSeries`/`setTitle`이
   `c:numCache`/`c:strCache`만 갱신한다. `c:f` 수식과 `c:externalData`(임베디드 워크북) 바이트는 보존하며,
   캐시만 바뀐 사실을 `chart.embeddedWorkbookSync`로 **명시 보고**한다. 슬라이드 복제는 이제 차트 파트와
   임베디드 워크북까지 **분리 복제**해 시리즈 편집이 원본 슬라이드로 전파되지 않는다(WO-0002A 한계 #2 해소).
3. **DOCX 머리글/바닥글·페이지 레이아웃(A303)** — `docx.headerFooter.create`가 새 `w:hdr`/`w:ftr` 파트 +
   관계 + `w:sectPr` 참조 + 콘텐츠 타입 Override를 한 묶음으로 만들고, `remove`가 참조를 지운다(파트는
   보존, `deletePart: true`면 미참조 시 삭제). `docx.section.setColumns`(다단)와
   `setPageNumbering`(`w:pgNumType`)을 추가했다.
4. **템플릿 기반 탐색·치환 + Cross-run(A304)** — 문단 안에서 여러 런에 걸친 매치를 치환하는 공용
   `replaceAcrossRuns`를 두 엔진이 공유한다. `pptx.text.replaceCrossRun`/`docx.text.replaceCrossRun`,
   `pptx.template.inspect|fill`, `docx.template.inspect|fill`(`{{key}}`, 공백 허용, `missing: keep|empty|fail`).
   치환문은 **매치가 시작하는 런**에 들어가 그 런의 서식을 유지한다.
5. **배치 원자성(A305)** — `pptx.batch.execute`/`docx.batch.execute`가 실행 **전에** 객체/파트 충돌을
   검사하고(`BATCH_CONFLICT`), `all-or-nothing`은 첫 실패에서 바깥 스냅샷까지 복원하며 건너뛴 명령을
   `skipped`로 보고한다. `best-effort`는 성공만 남긴다. 배치 하나는 Undo 한 단계다.
6. **트랜잭션·Undo/Redo(A306)** — `DocumentKernel`이 스테이징 스냅샷·커밋 Undo 지점·재실행 스택을
   소유한다. `pptx|docx.transaction.begin|apply|commit|abort|status`, `history.undo|redo|state`.
   실패한 `apply`는 성공으로 바뀌지 않고 앞선 스테이징을 훼손하지 않으며, abort는 시작 파트·리비전·바이트를
   그대로 복원한다. 트랜잭션 중 외부 변경은 `STALE_REVISION`으로 거부한다.
7. **Stable Object Reference 수명주기(A307)** — 세션 장부가 발급 시점 지문(텍스트·shapeId·kind·partName)을
   보존하고 `ref.check`가 `valid`/`moved`(canonicalRef)/`invalidated`(사유)를 명시한다. DOCX 문단은
   삽입/삭제로 밀려도 **유일한 지문**이면 새 인덱스를 찾아 주고, 후보가 둘 이상이면 `ambiguous`로
   무효화한다. 지문은 문서에 쓰지 않는다.
8. **Command/Capability Inventory(A308)** — `pptx|docx.capability.inventory`가 함수 카탈로그·Capability·
   미지원 목록·트랜잭션/배치/Undo 지원 여부를 머신 판독으로 낸다. 계약에 `CommandResult`(B의 워크벤치
   봉투와 동일 필드)와 Transaction/History/Batch 타입을 추가하고, `toCommandResult()`로 실행 봉투를 변환한다.
9. **CLI 확장(A309)** — `capability`·`layout`·`chart`·`template`·`batch`·`tx run`·`check` 추가. 문서 연산은
   여전히 전부 엔진에 위임하며, `tx run`은 한 프로세스에서 begin→apply→commit/abort를 수행한다.
10. **결정론·보존** — 새 경로도 `meta.changedParts` 밖 파트는 바이트 동일(테스트 단언). No-op 내보내기
    원본 바이트, DOCX 생성 결정론, 편집→재열기→재저장 동일 바이트 유지.

---

## 2. Gate A3 판정

| Gate A3 요구 | 판정 | 증거 |
| --- | --- | --- |
| PPTX 복합 객체 제어 PASS | **PASS** | `packages/pptx/test/advanced.test.ts`(11) · `tests/core/gate-a3.test.ts` — 레이아웃 materialize + 차트 + 도형/표/노트/cross-run을 한 세션에서, 재열기 확인 |
| DOCX 복합 객체 제어 PASS | **PASS** | `packages/docx/test/advanced.test.ts`(8) · `gate-a3.test.ts` — 문단·다단·페이지 번호·머리글 생성·표·템플릿 |
| Batch Execution PASS | **PASS** | `tests/core/transaction.test.ts`(10) — all-or-nothing 롤백·skipped, best-effort, 객체/파트 충돌 |
| Transaction Rollback PASS | **PASS** | `transaction.test.ts` — apply 실패 무변경·스테이징 유지, abort 원복(매니페스트 동일), STALE_REVISION |
| Undo / Redo PASS | **PASS** | `transaction.test.ts`·`gate-a3.test.ts` — 커밋 1단위 Undo, redo 재적용, redo 스택 정리, 변경 파트 보고 |
| Stable Reference 검증 PASS | **PASS** | `tests/core/reference-lifecycle.test.ts`(7) — valid/moved(canonicalRef)/invalidated(ambiguous·not-found) |
| 기존 기능 Regression PASS | **PASS** | A0·A1·A2 298건 전부 PASS + `gate-a3.test.ts` 회귀 3건 (60/61 파트 보존·No-op·객체 제어) |
| 공용 계약 호환성 | **PASS** | 카탈로그 74함수(생성 2 제외) 전수 바인딩, 계약 `0.4.0` 추가만, B 코드 무수정으로 395 테스트·E2E 18 통과 |

병합 후 통합 검증(중요): 머지 시점에 `beta`에는 Pickle B의 **WO-0002B(Gate B2)** 커밋
(`e8bd8c1`)이 먼저 들어와 있었다. 우리 브랜치는 B 소유 파일을 건드리지 않아 충돌 없이 스쿼시 머지됐고,
병합된 `beta@676ce1d`에서 **394/394**, 하드닝 `beta@2c5930a`에서 **395/395 테스트 PASS**(A 352 + B 신규 43), `typecheck`·`build`·Playwright·
Schema Oracle·Pages 배포 CI 전부 success를 확인했다. 즉 엔진 계약 확장이 B의 새 워크벤치·XLSX 작업과
함께 동작한다.

추가 증거:

- `npx tsx docs/engineering-a/wo-0003/tools/validate-wo-0003.ts` → **6/6 valid**
  (픽스처 4 + 레이아웃/차트/cross-run/차트 복제 PPTX + 머리글 생성/다단/페이지 번호/템플릿 DOCX).
- E2E 18/18 PASS (B의 Playwright 스모크, 엔진 연동 포함) — `apps/workbench` 무수정.

---

## 3. Work Package 구현 (A301~A310)

### A301 — PPTX Master / Layout / Theme 보존 + Placeholder

| 함수 | 동작 |
| --- | --- |
| `pptx.layout.inspect` | 마스터(테마 파트 포함)·레이아웃(type·name·matchingName)·placeholder(type/idx/이름/원단위 좌표)·슬라이드별 사용 레이아웃·테마 목록 |
| `pptx.slide.add` (`materializePlaceholders`) | 레이아웃의 `p:sp`+`p:ph` 도형 원문 복제, 새 `p:cNvPr@id`, 텍스트 비움, 제목(`title`/`ctrTitle`)은 `title`로 채움. 날짜·바닥글·슬라이드 번호는 기본 제외(`includeUtilityPlaceholders`로 포함) |

- 레이아웃 선택 규칙은 기존과 같다(`layoutPartName`/`layoutIndex`/삽입 위치 이웃). 제목 placeholder가
  없는 레이아웃(Blank 등)이면 기존처럼 제목 텍스트 상자를 만든다.
- 마스터·레이아웃·테마 파트는 모든 경로에서 쓰지 않는다 — 편집 산출물에서 바이트 동일을 테스트로 고정.

### A302 — PPTX Chart / Series Data

| 함수 | 동작 |
| --- | --- |
| `pptx.chart.inspect` | 슬라이드의 `p:graphicFrame` → `c:chart r:id` → 차트 파트. 종류·제목·범례·시리즈(name/categories/values/formula/format)·`c:externalData` 관계·임베디드 워크북 파트 |
| `pptx.chart.setSeries` | `seriesIndex`(배열 위치)로 지목. `c:tx`(이름)·`c:cat`·`c:val`의 캐시만 재작성(`ptCount`+`pt`), `formatCode` 보존 |
| `pptx.chart.setTitle` | `c:title` rich text 첫 `a:t` 교체, 없으면 `c:title`을 스키마 첫 자리에 생성, `null`이면 제거 |
| `pptx.slide.duplicate` | 차트 관계를 **새 차트 파트 + 의존 패키지(임베디드 워크북)·이미지**로 복제하고 슬라이드 관계 Target만 재작성 |

- 캐시 편집은 워크시트 데이터(`c:f`, 임베디드 xlsx)를 바꾸지 않는다 → `meta.unsupported`에
  `chart.embeddedWorkbookSync`(`ignored`, 파트 명시)로 보고한다. 거짓 성공 없음.
- 복제는 `shareCharts: true`로 기존(공유) 동작을 선택할 수 있다. 기본은 분리.

### A303 — DOCX Header / Footer / Page Layout

| 함수 | 동작 |
| --- | --- |
| `docx.headerFooter.create` | 섹션+역할+타입에 파트가 없으면 `word/headerN.xml`/`footerN.xml` 생성(`w:hdr`/`w:ftr`), `document.xml.rels` 관계, `w:sectPr` 참조(스키마 순서), 콘텐츠 타입 Override. 있으면 재사용(`reused: true`) |
| `docx.headerFooter.remove` | `w:sectPr` 참조 제거, 다른 섹션이 안 쓰면 관계 정리, 파트는 보존(옵션 `deletePart`) |
| `docx.section.setColumns` | `w:cols`(`num`/`space`/`sep`, 개별 `w:col` 폭) |
| `docx.section.setPageNumbering` | `w:pgNumType`(`start`/`fmt`) |

- 새 파트는 최소 네임스페이스(`w`, `r`)만 선언한다. 기존 머리글 파트는 건드리지 않는다.
- `docx.headerFooter.setText`의 기존 폴백(지정 타입 없으면 첫 참조) 동작은 그대로 유지한다.

### A304 — Template 기반 객체 탐색·치환 (+ Cross-run)

- 공용 `replaceAcrossRuns(xml, runs, find, replace)` — 문단 그룹(파트·도형·셀·문단) 단위로 런 텍스트를
  이어 붙여 매치를 찾고, 매치 시작 런에 치환문을 넣고 나머지 런에서는 매치 글자만 지운다. 런 요소는
  남기므로 문단 구조·서식이 보존된다.
- 공용 `scanTemplateTokens`/`fillTemplate` — `{{key}}`(공백 허용, `open`/`close` 설정), `missing:
  keep|empty|fail`. `fail`이면 첫 누락 키에서 `TARGET_NOT_FOUND`로 실패하고 문서는 무변경.
- `pptx.template.inspect|fill`, `docx.template.inspect|fill` — PPTX는 슬라이드 전체(도형·표 셀 포함),
  DOCX는 본문 + 기존 머리글/바닥글 파트. `pptx.text.replaceCrossRun`/`docx.text.replaceCrossRun`도 제공.

### A305 — Batch Command Execution

- 엔진 공통 `executeKernelBatch`(core): 실행 전 키 충돌 검사 → 바깥 스냅샷 → 순차 실행 →
  all-or-nothing 복원 / best-effort 유지 → 변경 파트·리비전·skipped 산출 → 커밋 시 Undo 1단위.
- 충돌 키: PPTX는 `slide`/`shape`/`run`/`chart`/`notes`, DOCX는 `paragraph`/`run`/`table`/`cell`/`section`/
  `headerFooter`/`image`. `conflictScope: 'part'`는 대상 파트 단위로 비교한다.
- 배치 안의 배치·트랜잭션은 `INVALID_REQUEST`로 거부한다.

### A306 — Transaction / Undo / Redo

- `DocumentKernel` 확장: `snapshot()/restore()`(기존) + `recordUndoPoint`, `undo()`, `redo()`,
  `historyState()`, `historySteps()`, `execute({ recordHistory: false })`.
- `TransactionManager`(core): begin(시작 스냅샷) → apply(커널 실행, `recordHistory: false`, 성공·실패 기록)
  → commit(변경 전체를 Undo 1지점으로) / abort(시작 스냅샷 복원·redo 스택 불변).
- 상태 기계: `open` → `committed`/`aborted`. 커밋·중단 후 재사용은 `INVALID_REQUEST`.
- 트랜잭션 중 커널 리비전이 밖에서 바뀌면 `STALE_REVISION`(스테이징 보존).

### A307 — Stable Object Reference 수명주기

- `ReferenceLedger`(세션): 발급 시점 지문을 **덮어쓰지 않는다**. `inspect()`가 발급 참조를 기억한다.
- `checkReference`(core): ① 원래 주소에 같은 지문이면 `valid` ② 주소가 비었거나 다른 객체면 지문으로
  문서 전체 검색 → 유일하면 `moved`(+`canonicalRef`, `outdated: true`) ③ 여럿이면 `invalidated(ambiguous)`
  ④ 없으면 `invalidated(not-found)` ⑤ 장부에 없는 참조는 `invalidated(unknown-reference)`.
- `pptx|docx.ref.check|refresh`로 노출. PPTX는 partName+shapeId라 슬라이드 이동에도 살아 있고,
  DOCX 문단·런은 인덱스 이동을 canonicalRef로 따라간다.

### A308 — Command / Capability Inventory

- `pptx|docx.capability.inventory` — 계약 버전, 함수 목록(표시명·보존 등급), Capability(지원/보존 기능),
  미지원 정책·목록, `transaction`·`batch`·`undoRedo`, `references: 'lifecycle'`.
- 계약 `CommandResult`/`CommandError`/`isCommandResult`/`COMMAND_RESULT_FIELDS` + core `toCommandResult()`.
  필드는 B 워크벤치와 동일(id·command·label·status·startedAt·finishedAt·durationMs·summary·data·warnings·error).
- 적합성 검사 CC-09~CC-13 추가(배치 원자성·트랜잭션·Undo/Redo·참조 수명주기·명령 봉투).

### A309 — CLI 확장

```
capability <file>
layout <file.pptx> [--slide N]
chart <file.pptx> [--slide N]
template <file> inspect|fill [--request JSON] [--out FILE]
batch <file> --request-file PATH [--out FILE]
tx <file> run --request-file PATH [--out FILE]
check <file> <ref>
```

- `batch`는 커밋되지 않으면 종료 코드 65, 파일을 쓰지 않는다.
- `tx run`은 `{ operations: [{operationId, functionId, request}], abortOnFailure? }`를 받아
  begin→apply→(실패 시 abort)→commit을 한 프로세스에서 수행한다(트랜잭션 상태는 프로세스 수명).

### A310 — 문서·인수인계

- 본 문서 + `QA_REPORT.md` + `HANDOFF_TO_B.md`, 스키마 오라클 도구
  `docs/engineering-a/wo-0003/tools/validate-wo-0003.ts`.

---

## 4. 계약 변경 (v0.3.0 → v0.4.0, 전부 추가)

| 변경 | 내용 | 호환성 |
| --- | --- | --- |
| `CONTRACT_VERSION` | `'0.4.0'` | 문자열 하드코딩 시 갱신 |
| `ObjectKind` | `'chartSeries'`·`'layout'`·`'master'`·`'theme'` 추가 | 추가만 — switch에 default 필요 |
| `ResolvedObjectReference` | `status?`·`reason?`·`canonicalRef?`·`revision?` | 선택 필드 |
| `ObjectReferenceCheck`/`ReferenceStatus` | 신규 | 신규 타입 |
| `Transaction`(result.ts) | `state?`·`stage?`·`status?` 선택 멤버, `TransactionCommit.detail?` | 기존 구현 그대로 동작 |
| `BatchResult` | `skipped?` | 선택 필드 |
| `Schema.JsonSchema.type` | `oneOf` 전용 스키마를 위해 **선택**으로 완화 | 기존 스키마 무영향 |
| `TransactionState`·`TransactionStatus`·`TransactionCommitResult`·`HistoryState`·`HistoryStep`·`UndoRedoResult`·`BatchExecutionSummary` | 신규 모듈 `transaction.ts` | 신규 |
| `CommandResult`·`CommandError`·`CommandStatus`·`isCommandResult`·`COMMAND_RESULT_FIELDS` | 신규 모듈 `command.ts` | 신규 (B 봉투와 필드 동일) |
| `CONFORMANCE_CHECKS` | CC-09~CC-13 추가 | 추가만 |

새 계약 함수 **38개**:

| 포맷 | functionId |
| --- | --- |
| PPTX (19) | `layout.inspect` · `chart.inspect` · `chart.setSeries` · `chart.setTitle` · `text.replaceCrossRun` · `template.inspect` · `template.fill` · `batch.execute` · `transaction.begin` · `transaction.apply` · `transaction.commit` · `transaction.abort` · `transaction.status` · `history.undo` · `history.redo` · `history.state` · `ref.check` · `ref.refresh` · `capability.inventory` |
| DOCX (19) | `headerFooter.create` · `headerFooter.remove` · `section.setColumns` · `section.setPageNumbering` · `template.inspect` · `template.fill` · `text.replaceCrossRun` · `batch.execute` · `transaction.begin` · `transaction.apply` · `transaction.commit` · `transaction.abort` · `transaction.status` · `history.undo` · `history.redo` · `history.state` · `ref.check` · `ref.refresh` · `capability.inventory` |

기존 36개 함수의 입력 스키마는 변하지 않았다(`pptx.slide.add`에 선택 필드 2개만 추가).

---

## 5. 보존·무결성 실측

| 지표 | 목표 | 실측 |
| --- | --- | --- |
| Required command tests | 100% PASS | **395/395** (신규 54) |
| Supported fixture reopen | 100% | 편집 PPTX/DOCX 재열기·재내보내기 동일 바이트 |
| No-op 원본 바이트 보존 | 100% | `export()` == 입력 (두 포맷, 생성물 포함) |
| 비대상 파트 변경 | 0 | 런 편집 60/61, 차트 편집 chart 파트 1개, 머리글 생성 시 document/rels/Content_Types만 |
| 마스터·레이아웃·테마 변경 | 0 | WO-0003A 전 시나리오에서 바이트 동일(테스트 단언) |
| 이미지·임베디드 워크북 유실 | 0 | 미디어 파트·xlsx 바이트 비교, 차트 복제 시 분리 복제본만 생성 |
| 관계 오류 | 0 | 모든 편집 후 `validate().ok`, 댕글링 0 |
| 스키마 위반 | 0 | SDK 오라클 6/6 valid |
| False success | 0 | 실패 6경로 + 배치 실패 + 트랜잭션 실패: `ok:false`·변경 파트 0·매니페스트 동일 |

구조 편집 후 파트 diff(테스트 단언):

- 슬라이드 추가(materialize): 신규 슬라이드·관계 + `presentation.xml`·rels·Override; 마스터/레이아웃/테마 0.
- 차트 시리즈: `ppt/charts/chart1.xml`만; 임베디드 xlsx 바이트 동일.
- 차트 복제: 신규 `chart2.xml`·rels·`Microsoft_Excel_Sheet1_chart2.xlsx`; 원본 chart1 바이트 동일.
- cross-run: 대상 슬라이드 파트만.
- DOCX 머리글 생성: `word/document.xml`·`document.xml.rels`·`[Content_Types].xml` 변경 + `footer2.xml` 추가;
  `styles.xml`·`numbering.xml`·`footnotes.xml`·`theme` 0.
- DOCX 다단/페이지 번호/템플릿: `word/document.xml`(+ 토큰이 있던 머리글 파트)만.

---

## 6. 결정론

| 검사 | 결과 |
| --- | --- |
| DOCX `createDocx` 같은 spec 2회 | 동일 바이트 (기존) |
| 편집 → 저장 → 재열기 → 재저장 | 두 포맷 동일 바이트 |
| Undo → 내보내기 | 직전 커밋 상태와 매니페스트 동일 |
| 트랜잭션 abort → 내보내기 | 시작 매니페스트와 동일 |
| 배치 all-or-nothing 실패 → 내보내기 | 시작 매니페스트와 동일 |
| `chart.setSeries` 같은 값 재실행 | 변경 파트 0(멱등) |

---

## 7. 알려진 한계 (Known Limitations)

1. **실제 Microsoft PowerPoint/Word 재열기 NOT RUN** — 환경에 Office가 없다. Open XML SDK 스키마 오라클
   6/6 valid로 대체했고, 실기 재열기는 WO-0004A/PO UAT에서 닫는다.
2. **차트 캐시 편집은 임베디드 워크북을 갱신하지 않는다** — 화면 값은 즉시 반영되지만 ‘데이터 편집’으로
   워크북을 열면 옛 값이 보인다. `chart.embeddedWorkbookSync`로 명시 보고하며, 워크북 동기화는 WO-0004A
   A404(차트/임베디드 자산 보존)에서 다룬다.
3. **차트 종류·축·서식 편집은 범위 밖** — 시리즈 캐시·제목만. 차트 추가/삭제, 축 범위, 데이터 레이블은
   미지원(보존).
4. **placeholder materialize는 도형(`p:sp`)만** — 레이아웃의 그림·표·차트 placeholder는 복제하지 않고
   `skipped`로 보고한다. 유틸리티 placeholder(날짜·바닥글·번호)는 기본 제외.
5. **DOCX 머리글/바닥글은 파트 생성·참조·텍스트까지** — 필드(PAGE/NUMPAGES) 삽입, first/even 페이지 설정
   (`w:titlePg`, `w:evenAndOddHeaders`)은 미지원.
6. **DOCX 표 열 삽입/삭제는 여전히 범위 밖**(`table.column`). PPTX 표도 행만.
7. **여러 런 치환은 첫 런 서식만 유지** — 매치가 걸친 다른 런의 서식(굵기 일부 등)은 합쳐지지 않는다.
   문단 전체 서식이 균일하지 않은 템플릿은 결과가 첫 런 기준이 된다.
8. **참조 지문은 세션 메모리** — 저장 후 재개방하면 `ref.check`가 `unknown-reference`가 될 수 있다.
   문자열 참조 자체는 영속 가능하며, 재개방 후에는 한 번 `resolve`/`inspect`로 장부를 채워야 한다.
9. **Undo 깊이 100** — 커밋 단위로 100단계. 초과 시 가장 오래된 단계부터 버린다.
10. **트랜잭션은 단일 세션·단일 스레드 전제** — 상태는 프로세스 메모리이며 CLI에서는 `tx run` 한 번이 단위다.
11. **그룹 도형 좌표·애니메이션·SmartArt·OLE·매크로** — 보존만 하고 편집하지 않는다(기존 한계 유지).
12. **XLSX는 범위 밖** — B 소유. `CommandResult`·`PartStore`·`ExecutionResult`는 그대로 재사용 가능.
13. **Tauri WebView·Node/브라우저 해시 동등성** — WO-0005A.

---

## 8. 다음 단계 — WO-0004A 준비 상태

이미 있는 것:

- 커널 스테이징·Undo 스택·트랜잭션 관리자 → A405(Transaction Rollback 강화)가 그 위에서 확장 가능.
- 파트 diff·매니페스트·관계 검증·자원 한도(open 경로) → A401/A402/A407의 기반.
- 차트·임베디드 파트 분리 복제 → A404(차트/임베디드 보존)의 증거.
- 스키마 오라클 도구·정규화 픽스처·395 테스트 회귀.

설계 과제:

- A401/A402: ZIP 전체 바이트 동등이 아닌 **파트 의미 보존** 지표 고정, 비대상 파트 전수 비교 하네스.
- A403: 폰트·테마·스타일 보존 — DOCX `word/fontTable.xml`, PPTX `theme` 전 필드 비교.
- A404: 임베디드 워크북 동기화 정책(캐시 우선 vs 워크북 재작성)과 실패 시 보고 규칙.
- A406/A407: 손상 문서·ZIP bomb·XML 엔티티 한도 — open 경로 한도를 편집 경로까지 일관 적용.
- A409: 골든 픽스처 15종 이상(PPTX/DOCX) — 현재 픽스처 4종을 확장.

---

## 9. 재현 명령

```bash
# 의존성 (Node 20.19+)
npm ci

npm run typecheck                       # packages · node driver · workbench
npx tsc -p apps/cli/tsconfig.json       # CLI
npm test                                # 395 tests
npm run build                           # workbench
npm run test:e2e                        # 18 E2E (LD_LIBRARY_PATH 주입 환경)

# 스키마 오라클 (ooxml-validate 0.0.5, 최초 1회 캐시)
npx tsx docs/engineering-a/wo-0003/tools/validate-wo-0003.ts

# WO-0002A 픽스처 오라클(회귀)
npx tsx docs/engineering-a/wo-0002/tools/validate-fixtures.ts --edited

# B 오라클(XLSX)
npm run qa:ooxml
```
