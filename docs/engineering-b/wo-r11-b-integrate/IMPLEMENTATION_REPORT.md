# WO-R11-B-INTEGRATE — R1.1 A+B 통합 연동 및 전환 구현 보고

**한눈 요약**: `feat/r11-a-contract-engine`(`f1385dc32765cb6885e836137a5844d6961dd471`) 기준으로 Draft PR `#65`(`feat/r11-b-xlsx-engine` `f2b8975`)와 PR `#64`(`feat/r11-b-indep-d3-d4-ime` `d8b7ffb`)를 충돌 없이 병합한 `feat/r11-b-integrate`에서 ① `packages/xlsx`를 `@pkpilot0026/contracts`·`@pkpilot0026/core` 정본 스키마·manifest·커널 표면에 배선(`mutates:false` 읽기 4함수, `OfficeCommand.history`, `TransactionManager.commit(id, history?)`, `KernelBatchMeta.history`, `markSaved(revision?)`, `historySteps()`), ② Workbench의 B 소유 XLSX 직접 편집 import 12개+1개를 `XlsxDocument.execute` 경유 계약 함수로 전환하고 스냅샷 히스토리를 제거(D-1·D-7, 경계 테스트 허용 목록 0건), ③ D-8 성능 재측정(읽기 비용 −94~−99%)을 완료했다. A 소유 패키지의 기능 로직·`.github/workflows/*`·`CONTRACT_FREEZE`·`releaseReady`는 변경하지 않았다(`tests/core/gate-a6.test.ts` 테스트 1곳의 amending 분기만 최소 수정, §2.4).

---

## 1. 브랜치 · 커밋 · 기준 SHA

| 항목 | 값 |
| --- | --- |
| 작업 브랜치 | `feat/r11-b-integrate` (worktree `/workspace/work/pkp0026-r11-integrate`) |
| 기준(A) | `feat/r11-a-contract-engine` `f1385dc32765cb6885e836137a5844d6961dd471` (CONTRACT_VERSION `1.1.0`, `CONTRACT_FREEZE.status='amending'`) |
| 병합 ① | `fc08013` merge `feat/r11-b-xlsx-engine` `f2b8975f605089901e0557894707d98304c82411` (PR #65) — 충돌 0 |
| 병합 ② | `9f52031` merge `feat/r11-b-indep-d3-d4-ime` `d8b7ffb55ace025b51786e53e49e1378bd48d017` (PR #64) — 충돌 0, 포함 |
| 통합 구현 커밋 | `eea514b` `feat(xlsx): @pkpilot0026/contracts·core 정본 계약 배선 + 읽기 4함수 mutates:false + 히스토리 메타(D-7·D-8)` |
| 통합 구현 커밋 | `132f23e` `feat(workbench): XLSX 편집을 XlsxDocument.execute 경유로 전환하고 스냅샷 히스토리 제거(D-1·D-7)` |
| 보고서 커밋 | 본 문서 + 증빙(`docs/engineering-b/wo-r11-b-integrate/`) |
| 절대 제약 | `main`/`beta` 직접 머지·푸시 없음 · `.github/workflows/*` 무변경 · `CONTRACT_FREEZE` 무변경 · `releaseReady:false` 유지 · A 소유 패키지(`contracts`·`core`·`pptx`·`docx`) 무변경 · 기존 A/B 브랜치 보존 · 이슈 #63 코멘트 미게시(§6 초안) |

---

## 2. 통합 항목별 결과 · A/B 스키마 불일치 발견·처리

### 2.1 `packages/xlsx` 정본 계약·커널 배선 (완료)

| 항목 | 결과 | 증거 |
| --- | --- | --- |
| `schemas.ts` 정본화 | `XLSX_FUNCTIONS`(20)·`XLSX_INPUT_SCHEMAS`·`XLSX_OUTPUT_SCHEMAS`·`XLSX_CATALOG_FUNCTION_IDS`를 `@pkpilot0026/contracts` 정본 재노출. 실행용 `*_INPUT_SCHEMA` 래퍼(`schemaId`·`validationMode:'strict'`·`maxPayloadBytes`: `cell.set` 64KiB, `range.set` 1MiB)는 정본 스키마를 그대로 사용. `XLSX_FUNCTION_IDS` 버전 게이트 유지(R1.0 3 ↔ 1.1.0 20) | `packages/xlsx/src/schemas.ts` |
| `manifest.ts` 정본화 | `@pkpilot0026/core`의 `XLSX_MANIFEST_SOURCE`·`XLSX_MANIFEST`·`validateXlsxManifest` 재노출(이중 정본 제거) | `packages/xlsx/src/manifest.ts` |
| 읽기 4함수 `mutates:false` | `xlsx.sheet.list`·`xlsx.sheet.read`·`xlsx.history.state`·`xlsx.transaction.status` 연산 정의에 `mutates:false` 연결(어댑터의 커널 옵션 `mutates` 제거 — 커널은 `operation.mutates===false`를 읽는다) | `session.ts` buildOperations |
| `OfficeCommand.history` | `execute(command: OfficeCommand)`로 확대(자체 `ExtendedCommand` 제거). `#pendingHistory`에 이번 명령의 `HistoryOptions`를 담아 트랜잭션 커밋 `transactions.commit(id, history)`·배치 커밋 메타(`KernelBatchMeta.history`)로 전달(PPTX·DOCX와 같은 패턴) | `session.ts` execute·applyTransactionCommit·applyBatchExecute |
| `markSaved(revision?)`·`historySteps()` | `markXlsxKernelSaved`(커널 `markSaved` 실제 호출, `true` 반환)로 전환. 세션에 `historyState()`·`historySteps()`·`workbookPackage(fileName?)`·`contentDigest()` 노출 | `kernel-adapter.ts`, `session.ts` |
| 기존 핵심 성과 무회귀 | `inlineStr`+`sharedStrings.xml` 비재번호, `StylesPatcher` append-only, `calcChain.xml` 제거+`fullCalcOnLoad="1"`, 표 머리글 `tableColumn@name` 동기화+`ColumnN` 보정, D-6/L-1 `localSheetId`·`activeTab` 재매핑, `afterRestore` 재파싱 — `packages/xlsx` 16파일 189 테스트 PASS | `npx vitest run packages/xlsx` |
| 모델-파트 수식 캐시 정합(통합 중 수정) | 외과 경로가 시트를 쓸 때 부분 재계산 결과(`expectedSheets`)를 파트에 기록하므로 세션 모델도 같은 값으로 교체 — 재개방 검증(`export-verified`)이 수식 캐시 차이 1건으로 실패하던 것을 근본 해소 | `session.ts#materialize` |
| `contentDigest()`(통합 중 추가) | 커널 리비전은 ZIP 컨테이너 바이트 해시라 undo 직후(내용 동일·재직렬화 바이트 상이) dirty 판정이 어긋난다 → 파트 내용 지문(`digestParts`)을 노출하고 Workbench `isOfficeDirty`(PPTX·DOCX와 같은 규칙)로 판정 | `session.ts`, `App.tsx` |

### 2.2 Workbench 전환 · `SnapshotHistory` 제거(D-1 · D-7) (완료)

| 항목 | 결과 |
| --- | --- |
| 직접 import 제거 | `App.tsx`의 B 소유 XLSX 편집 함수 12개(`addSheet`·`addSheetToPackage`·`clearRange`·`deleteSheetFromPackage`·`duplicateSheetInPackage`·`mergeRange`·`removeSheet`·`renameSheet`·`renameSheetInPackage`·`setCellInput`·`setRangeStyle`·`unmergeRange`)와 `xlsx-save.ts`의 `setCellInput` 1개 제거 → 13개 전부 `XlsxDocument.execute` 경유 계약 함수(`xlsx.cell.set`·`xlsx.range.set/clear/style/merge/unmerge`·`xlsx.sheet.add/rename/remove`·`xlsx.transaction.*`·`xlsx.history.*`)로 전환 |
| 세션 수명 | lazy `import('@pkpilot0026/xlsx/session')`(번들 분리 chunk 38.22kB gzip 11.74kB). 열기=원본 바이트로 세션 생성, 레거시 패키지 편집(`chart-title`·`table-update`) 뒤에는 세션 폐기 후 현재 패키지에서 재생성, 새 문서는 `writeXlsxBrowser`로 직렬화해 생성 |
| 셀 편집 | `commitCell`·저장 전 flush(`applyCellInput` 훅) 모두 `xlsx.cell.set`. 입력 문자열은 `parseCellInput` 규칙으로 태그드 `CellValue` 변환. `mergeKey: cell:<sheet>!<addr>`+`coalesce`로 연속 타이핑을 한 Undo 단위로 묶고, 선택·시트·노드·모드 전환·저장·undo/redo·열기·새 문서 경계에서 `breakChain:true` 소비 |
| 빠른 동작 | 서식·병합·병합 해제·지우기 → `xlsx.range.style/merge/unmerge/clear`. 시트 추가·이름 변경·삭제 → `xlsx.sheet.add/rename/remove`. 시트 복제 → 계약 전용 함수 부재로 **계약 함수 조합**(`xlsx.sheet.add`+`range.set`+`range.style`+`range.merge`, 트랜잭션 1개 = Undo 1단계, `App.tsx#duplicateSheetQuick` → `lib/xlsx-session.ts#duplicateSheetOperations`). 한계: 셀 메모·열 너비·틀 고정은 계약 함수 범위 밖이라 미복제(구 `copySheet`도 rows/columns/merges만 복사) |
| 명령 패널 | `lib/xlsx-session.ts#mapXlsxCommand`: `write-cell`·`write-range`·`clear-range`·`style-range`·`merge-cells`·`unmerge-cells`·`add-sheet`·`delete-sheet`·`rename-sheet`·`duplicate-sheet` 10종을 계약 요청으로 매핑(`range.clear`의 `keepStyle`→`what:'contents'|'all'`, `write-range` 단일 셀 자동 확장·짧은 행 무변경 패딩 등 기존 `writeRange` 의미 보존). 읽기 전용·`chart-title`·`table-update`는 기존 `runCommand` 경로 유지(패키지 파트 명령은 세션 폐기) |
| 배치 패널(XLSX) | 한 트랜잭션으로 묶어 단계별 `xlsx.transaction.apply`, all-or-nothing 실패 시 `abort`(전체 롤백·뒤 단계 skipped), best-effort는 부분 커밋(1 Undo 단위, 라벨 `배치 실행`). 읽기 명령은 `runCommand`로 현재 세션 상태를 읽는다. `chart-title`·`table-update`(패키지 파트 편집)는 배치에 넣을 수 없다는 명확한 단계 오류로 처리(단일 명령 실행 안내) |
| `SnapshotHistory` 제거 | `lib/history.ts`는 `emptyHistory()`만 남김(워크벤치 소스 내 `SnapshotHistory` 문자열 0건 — 경계 테스트 ④로 고정). `undoAction`/`redoAction` XLSX 분기는 `xlsx.history.undo/redo` → 반환 `HistoryState`·`UndoRedoResult.label` 표시, dirty는 저장본 마크(리비전+내용 지문)와 비교. 저장 성공 시 `doc.markSaved(doc.revision.revision)`+저장 마크 갱신+`breakChain` |
| 검사기 | `undo.source = 'engine'`(XLSX도 엔진 히스토리), 문구 `엔진 XLSX · 되돌리기 N · 다시 M`, 제목 `공용 엔진 히스토리(xlsx.history.*)` |
| 경계 테스트 | `tests/core/wo-r11-b-boundary.test.ts` — B 소유 직접 import 허용 목록 **0건**, ④ SnapshotHistory 참조 0건 + `xlsx.history.undo/redo/state`·`.markSaved(` 존재 고정. `office.ts`의 엔진 직접 import 4개는 A 협의 항목으로 기존 허용 유지 |
| E2E 기대 갱신 | `tests/e2e/workbench-b3.spec.ts:308` `inspector-undo` 문구 `스냅샷`→`엔진`(D-7 일원화 반영, 1줄) |
| 신규 단위 테스트 | `apps/workbench/src/lib/__tests__/r11-b-xlsx-session.test.ts` 12건 — 입력 변환·명령 매핑 10종·시트 복제(실제 문서 값/서식/병합 일치·Undo 1회)·실패 abort 롤백·`mergeKey`/`breakChain`/`markSaved` 체인 종료 |

### 2.3 A/B 스키마 불일치 발견·처리 내역

A 정본(`packages/contracts/src/xlsx-functions.ts`)과 B 초기 구현(`packages/xlsx/src/schemas.ts`)의 차이를 전수 비교(`tmp` 비교 스크립트로 20함수 입력·출력·카탈로그 diff)하고 **정본(A) 채택**을 원칙으로 정리했다.

**(1) 입력 스키마 — 정본 채택 (B 실행 래퍼가 정본 JSON Schema를 그대로 사용)**

| 함수 | A 정본 | B 초기 | 처리 |
| --- | --- | --- | --- |
| `xlsx.range.set` (`CELL_VALUE.result`) | `oneOf [null, boolean, number, string]`(원시 스칼라) | 계약 타입 `CellValue`의 태그드 결과 `{kind:'number', value:14}` | **불일치 — B 실행 경계에서 흡수**: `range.set` 실행 스키마의 `result`에만 태그드 `CellValue` 변형을 `oneOf`로 추가(`schemas.ts#acceptTaggedFormulaResult`), `session.ts#fromOfficeValue`는 태그드·원시 스칼라 둘 다 해석. A 정본 수정 요청(계약 타입과 스키마 불일치) |
| `xlsx.range.set` | `values` 행 길이·셀 수 상한 없음 | 행 길이 maxLength 21/2, maxItems 100,000/16,384 | 정본 채택(셀 수 상한 100,000은 세션 상수 `LIMITS`로 유지) |
| `xlsx.range.clear/style/merge/unmerge` | `range` 길이 제한 없음 / style `numFmt` maxLength 64, title `CellStylePatch` | `range` 제한 / `numFmt` 255·minLength 1, title `XlsxCellStylePatch` | 정본 채택(엔진 사용 값 64자 이내) |
| `xlsx.sheet.add` | `name` maxLength 64, `index` minimum 0 | `name` 255, `index` max 1,048,576 | 정본 채택(시트명 규칙은 엔진 검증이 31자로 수행) |
| `xlsx.sheet.rename` | `name` minLength 1, maxLength 31 | `name` 255 | 정본 채택(엑셀 31자 규칙과 일치) |
| `xlsx.transaction.apply` | `functionId` minLength 3, `request` `{type:'object'}`, `expectedRevision` `{type:'string'}` | minLength 1 / `additionalProperties:true` / minLength 1·maxLength 128 | 정본 채택 |
| `xlsx.batch.execute` | `operations` maxItems 1000, `functionId` minLength 3 | maxItems 500, minLength 1 | 정본 채택 |
| 빈 입력·각 요청 title/description | 공통 `XlsxEmptyRequest`, `XlsxTransactionIdRequest` 등 | 함수별 title | 정본 채택 |

**(2) 출력 스키마 — 결정적 불일치 1건, B 엔진 유지·A 수정 요청(보고만)**

| 함수 | A 정본 `output@1` | B 엔진 실제 출력 | 처리 |
| --- | --- | --- | --- |
| `xlsx.sheet.list` / `xlsx.sheet.add` / `xlsx.sheet.rename` / `xlsx.sheet.remove` | `sheets: string[]` | `sheets: {sheet, index}[]` (R1.0 `packages/xlsx/test/session.test.ts`·`tests/support/xlsx-contract.ts` XC-05 기대) | **엔진 출력 변경 없음(R1.0 무회귀)** — A contracts 출력 스키마를 엔진 출력에 맞춰 수정 필요(또는 엔진 개편 결정). `manifest`가 A 정본을 재노출하므로 문서-구현 불일치로 기록 |
| 그 외(제목·설명, `transaction.apply` title, `staged`·`error` 스키마 등) | A 정본 | B 정의 | 정본 채택 |
| 카탈로그 | errorCodes 11종(`AMBIGUOUS_TARGET` 포함), displayName 일부, evidence 경로 | errorCodes 10종 | 정본 재노출(11종) |

**(3) 용어·버전 정렬 잔여**

- 엔진 출력 `functionVersion:'1.0.0'` ↔ `CONTRACT_VERSION:'1.1.0'` — A의 ENGINE_API 표기 규칙(보완 7) 확인 후 후보 전 정렬.
- `xlsx.range.unmerge` No-op(`removed:[]`) vs 기존 명령 `no-merge` 오류 — A ENGINE_API 명시 예정 항목.
- `xlsx.range.style` borderId=0 한계, `xlsx.sheet.rename` 시트 참조 미갱신(known limitation 보고) — B 구현 유지.
- `xlsx.sheet.duplicate` 부재 — 워크벤치가 계약 함수 조합 트랜잭션으로 구현(§2.2), R1.2 후보.

### 2.4 A 소유 파일 최소 수정 1건(보고)

| 파일 | 수정 | 사유 |
| --- | --- | --- |
| `tests/core/gate-a6.test.ts` | amending 분기 `r11New` Set에 XLSX 신규 17함수 ID 추가(+17줄) | A `f1385dc` 시점에는 `XLSX_FUNCTION_IDS`가 3함수라 77함수 레거시 대조가 성립했으나, B 20함수 랜딩(`CONTRACT_VERSION 1.1.0`)으로 94개가 세어져 FAIL. A 생성기(`build-release-docs.ts`)·Capability Matrix 재생성 전까지의 최소 수정 — A 확인 후 생성기 정리 시 흡수 요망. **제품 로직·패키지 코드 아님** |

### 2.5 현재 파일 변경 목록(핵심)

- 수정: `packages/xlsx/src/{schemas,manifest,kernel-adapter,session}.ts`, `packages/xlsx/test/xlsx-contract-r11.test.ts`, `apps/workbench/src/App.tsx`, `apps/workbench/src/lib/{history,xlsx-save}.ts`, `tests/core/{gate-a6,wo-r11-b-boundary}.test.ts`, `tests/e2e/workbench-b3.spec.ts`
- 신규: `apps/workbench/src/lib/xlsx-session.ts`, `apps/workbench/src/lib/__tests__/r11-b-xlsx-session.test.ts`, `docs/engineering-b/wo-r11-b-integrate/{IMPLEMENTATION_REPORT.md,evidence/perf-session-r11-integrate*.json}`

---

## 3. D-8 성능 재측정 비교

하네스: `docs/engineering-b/wo-r11-b-xlsx/perf-session.ts`(동일 스크립트, 1회 워크오프 + 5회 중앙값, Node v24.11.0). 증빙: `docs/engineering-b/wo-r11-b-integrate/evidence/perf-session-r11-integrate.json`(+ `-run2.json` 안정성 확인). baseline=`beta@d0feb1b`, after=PR #65 구현 후(beta core, `mutates` 미반영 상태), **integrate=본 브랜치**(A 정본 core + `mutates:false` + 히스토리 메타 배선).

**세션 커널 경로 중앙값(ms) — baseline → after → integrate(run1)**

| 픽스처(크기) | open | sheet.list | sheet.read | cell.set | range.set | undo | redo | export | reopen |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 01-minimal (4,983B) | 5.46→3.78→4.49 | 0.05→1.95→**0.06** | 0.06→2.20→**0.05** | 3.27→4.14→3.98 | —→3.59→3.85 | 0.02→4.26→4.65 | 0.01→4.37→4.71 | 3.92→0.30→0.34 | 3.93→4.28→4.21 |
| 15-mixed-complex (8,934B) | 5.40→5.67→7.10 | 0.06→2.93→**0.09** | 0.06→2.93→**0.06** | 2.93→5.79→7.12 | —→5.83→6.57 | 0.02→6.26→7.88 | 0.01→6.69→7.56 | 1.45→0.46→0.57 | 4.70→5.90→7.16 |
| 14-large-2000 (69,883B) | 154.93→152.30→169.10 | 0.72→64.54→**1.00** | 1.97→64.44→**3.76** | 53.27→115.44→128.93 | —→115.08→120.37 | 0.99→173.26→180.88 | 1.00→170.83→185.61 | 24.16→6.06→6.29 | 135.46→145.46→154.79 |
| synthetic-5000 (186,209B) | 323.03→357.04→381.04 | 1.33→135.86→**1.50** | 5.79→139.13→**4.73** | 134.92→289.78→314.88 | —→305.08→317.29 | 1.29→462.44→503.62 | 1.81→469.66→503.62 | 61.82→16.84→18.50 | 334.47→393.04→436.38 |

- 안정성(run2 중앙값): 14-large list 0.85 / read 3.31 / cell.set 130.66 / range.set 126.37 / undo 181.12 / redo 181.50 / export 6.11 / open 172.28 / reopen 162.42 — run1과 ±1~5% 이내. synthetic-5000 list 1.50 / read 5.91 / cell.set 320.16 / export 16.80 / open 382.90 / reopen 431.40.

**해석(수치 그대로)**

- **읽기 — `mutates:false` 랜딩 효과 확인(D-8 핵심)**: 14-large-2000 `sheet.list` 64.54→**1.00ms(−98.4%)**, `sheet.read` 64.44→**3.76ms(−94.2%)**; synthetic-5000 `sheet.list` 135.86→**1.50ms(−98.9%)**, `sheet.read` 139.13→**4.73ms(−96.6%)**. 소형 픽스처도 after의 2~3ms 오버헤드가 baseline 수준(0.05~0.09ms)으로 회복 — 읽기 경로의 스냅샷·전 파트 SHA-256·validate·save 비용이 제거됐다.
- **쓰기(`cell.set`·`range.set`·`undo`·`redo`)**: `mutates:false` 대상 아님. after 대비 14-large 115.44→128.93ms(+11.7%), 5000 289.78→314.88ms(+8.7%) — A 정본 core(커맨드 히스토리 메타·`historySteps` 기록·정본 검증) 랜딩분. baseline(53.27/134.92ms) 대비로는 약 2.3~2.4배로, 커널의 전 파트 `validate()`·변경 시 전 ZIP `save()` 비용이 남아 있다(코어 소유 잔여 항목, 후보 전 재측정 또는 코어 최적화).
- **export**: after와 같은 수준(6.06→6.29ms, 16.84→18.50ms; run2 6.11/16.80) — baseline 대비 −74%. 커널이 계산한 바이트 반환 구조 유지.
- **open/reopen**: after 대비 +5~11%(152.30→169.10ms, 357.04→381.04ms) — 정본 core 리비전·검증 포함 비용, 안정적.
- **heapΔ**: GC 미강제 측정으로 ±수십 MB 변동(run1/run2 부호가 바뀜) — 추세 해석은 후보 게이트 재측정에서 확정.
- **D-8 잔여 보고**: 쓰기 경로의 커널 `validate()`·전 ZIP `save()` 비용과 `open/reopen` 소폭 증가는 `packages/core` 소유이며 B가 임의 변경할 수 없다(A·PO 판단 항목).

---

## 4. 검증 표 (실행한 것만 PASS)

| # | 검증 | 명령 | 결과(실행 수치) | 상태 |
| --- | --- | --- | --- | --- |
| 1 | Unit 전체 (Vitest) | `npx vitest run` | worktree(전체 이력 fetch): **835 tests / 68 files — 834 PASS · 1 FAIL**(`tests/core/wo-r10-hotfix-a.test.ts` C13 — 감사 SHA `d942f76`이 `origin/beta` 이력에 없어 FAIL. A 브랜치 `f1385dc` 단독 worktree에서도 동일 FAIL(38/39) 확인 = **pre-existing 환경 이슈**, A 소유 테스트·도구). **단일 ref 클론(CI 등가)**: **835/835 PASS (68 files)** — C13 SKIP. 내역: 기준선(A 101 + B 36 + PR #64 26 + 기존) + 신규 `r11-b-xlsx-session` 12건 | PASS(단일 ref 835/835) · 참고 C13 pre-existing |
| 2 | 패키지 타입 검사 | `npx tsc -b packages/tsconfig.json` | exit 0 | PASS |
| 3 | 전체 타입 검사 | `npm run typecheck` (packages · node · apps · adapters · cli) | exit 0 | PASS |
| 4 | Workbench 빌드 | `npm run build` | `vite build` exit 0 (✓ built in 761ms; 세션 chunk `session-*.js` 38.22kB / gzip 11.74kB lazy) | PASS |
| 5 | 릴리스 매니페스트 점검 | `npm run qa:release-manifest` | worktree(fetch 상태): 9/13 PASS · FAIL 4 — C05(A `f1385dc` `ENGINE_API.md` 개정분 해시 불일치·매니페스트 재생성 전), C08·C09(후보 커밋·제품 경로 변경 — 후보 고정 전 정상), C13(pre-existing 환경). 단일 ref 클론: 9/13 PASS · SKIP 3 · **FAIL 1(C05, A amending 몫)**. `docs/release/*` 무변경 | FAIL(A 소유 매니페스트 재생성 게이트 — 이번 작업 범위 밖, 원인 기록) |
| 6 | Playwright E2E (Chromium headless shell 1259) | `LD_LIBRARY_PATH=<chrome-libs2 sysroot> npx playwright test` (16 spec) | **171 passed (1.4m)** — workbench-xlsx 6, b2 14, b3 14, r11-b-indep 11, ui p0·p1, office 6, hotfix, perf, responsive, security, real-files, desktop-adapter, workbench 6 전부 PASS. 환경: 시스템에 없는 Chromium 공유 라이브러리를 `/workspace/work/chrome-libs2/root/usr/lib/x86_64-linux-gnu`로 보완 | PASS |
| 7 | D-8 성능 재측정 | `npx tsx docs/engineering-b/wo-r11-b-xlsx/perf-session.ts r11-integrate`(+run2) | §3 표 · 증빙 JSON 2벌 | PASS |
| 8 | OS 실제 한글 IME | — | 미실행(실기기 필요) | NOT RUN |
| 9 | Desktop G10 실기(Windows x64 / macOS arm64) | — | 미실행 | NOT RUN |
| 10 | `qa:preservation:b` / `qa:ooxml:b` / `qa:perf:b` | — | 미실행(후보 고정 전 A·PO 게이트) | NOT RUN |

참고: Playwright 실행이 `docs/engineering-b/wo-0004/evidence/perf-browser.json`을 재생성했으나 이번 범위 밖 증빙 churn이라 되돌렸다(무변경).

---

## 5. 남은 PO · Duet 게이트 항목

1. **A — contracts 출력 스키마 정합**: `xlsx.sheet.list/add/rename/remove` `output@1`의 `sheets: string[]`을 B 엔진 실제 출력 `{sheet,index}[]`에 맞춰 수정(또는 엔진 변경 결정).
2. **A — `CELL_VALUE.result` 정본 스키마**: 계약 타입 `CellValue`(태그드)와 스키마(`oneOf` 스칼라) 불일치 수정. B 실행 경계는 현재 둘 다 수용.
3. **A — 생성기·게이트 재생성**: `build-release-docs.ts`·`CAPABILITY_MATRIX.md`·`RELEASE_MANIFEST.json`·`evidence/xlsx-contract.json` 재생성(현재 `qa:release-manifest` C05 FAIL은 A `f1385dc`가 `ENGINE_API.md`를 개정했기 때문). `tests/core/gate-a6.test.ts` amending `r11New` XLSX 17함수 추가분은 A 생성기 정리 시 흡수 필요.
4. **A — `functionVersion` 표기 정렬**: 엔진 출력 `'1.0.0'` ↔ `CONTRACT_VERSION '1.1.0'` 규칙 확정.
5. **계약 동결 전환**: `CONTRACT_FREEZE.status='rc-frozen'`·`releaseReady:true` 승격은 PO/A 몫(현재 amending·false 유지). 후보 전 `qa:ooxml:b`·`qa:preservation:b`·`qa:perf:b` 재측정, Claude Duet 독립 QA, Playwright CI, G10 Desktop 실기, OS 실제 IME, PO UAT.
6. **D-8 잔여(코어 소유)**: 쓰기 경로 커널 `validate()`·전 ZIP `save()` 비용, open/reopen 소폭 증가 — 후보 전 재측정 또는 코어 최적화 판단.
7. **기능 한계 기록**: 시트 복제의 메모·열 너비·틀 고정 미복제(`xlsx.sheet.duplicate` 부재, R1.2 후보) / 배치 패널의 `chart-title`·`table-update` 미지원 처리 / `xlsx.range.unmerge` No-op vs `no-merge` 오류 차이 / `xlsx.sheet.rename` 시트 참조 미갱신 / `office.ts` 엔진 직접 import 4개(A 협의 항목 유지).

---

## 6. 이슈 #63 코멘트 초안 (게시하지 않음 — 보고서에만 남김)

> **Pickle B — R1.1 A+B 통합 연동(`feat/r11-b-integrate`) 완료 보고 (초안)**
>
> - 브랜치 `feat/r11-b-integrate`, 기준 `feat/r11-a-contract-engine` `f1385dc3`. 통합 커밋 `fc08013`(PR #65 `f2b8975` 병합)·`9f52031`(PR #64 `d8b7ffb` 병합)·`eea514b`·`132f23e`. Draft PR 생성(대상 `beta`).
> - `packages/xlsx`: `@pkpilot0026/contracts` `XLSX_FUNCTIONS`(20)·`XLSX_INPUT_SCHEMAS`·`XLSX_OUTPUT_SCHEMAS`와 `@pkpilot0026/core` `XLSX_MANIFEST`/`validateXlsxManifest()` 정본을 재노출·배선. 읽기 4함수(`sheet.list`/`sheet.read`/`history.state`/`transaction.status`) `operation.mutates:false`. `OfficeCommand.history`(`label`·`targetRef`·`mergeKey`·`coalesce`·`breakChain`) → `#pendingHistory` → `TransactionManager.commit(id, history?)`·`KernelBatchMeta.history`. `markSaved(revision?)`·`historySteps()`·`historyState()` 노출. 기존 외과 경로(sharedStrings 비재번호·StylesPatcher append-only·calcChain 제거·표 머리글·D-6·afterRestore) 무회귀.
> - Workbench D-1·D-7: B 소유 XLSX 직접 import 13개 → `XlsxDocument.execute` 계약 함수 경유. `SnapshotHistory` 제거→엔진 히스토리 일원화(경계 테스트 허용 목록 0건·SnapshotHistory 0건). 시트 복제는 계약 함수 조합(트랜잭션 1 Undo).
> - D-8 재측정(Node v24.11.0, 중앙값): 14-large-2000 `sheet.list` 64.54→1.00ms(−98.4%), `sheet.read` 64.44→3.76ms(−94.2%); synthetic-5000 `sheet.list` 135.86→1.50ms(−98.9%), `sheet.read` 139.13→4.73ms(−96.6%). `cell.set` 115.44→128.93ms / 289.78→314.88ms, `export` 6.06→6.29ms / 16.84→18.50ms, `open` 152.30→169.10ms / 357.04→381.04ms.
> - 검증: Vitest 단일 ref 835/835 PASS(전체 fetch worktree 834/835 — C13은 A `f1385dc` 단독에서도 FAIL하는 pre-existing) · `tsc -b packages/tsconfig.json` · `npm run typecheck` · `npm run build` PASS · Playwright 171/171 PASS · `qa:release-manifest` 단일 ref 9/13 PASS·SKIP 3·FAIL 1(C05, A `f1385dc` `ENGINE_API.md` 개정분 — 매니페스트 재생성 필요). OS 실제 IME·Desktop G10은 NOT RUN.
> - A 확인 요청: (1) `xlsx.sheet.list/add/rename/remove` 출력 스키마 `sheets: string[]` ↔ B 엔진 `{sheet,index}[]` 정합, (2) `CELL_VALUE.result` 스키마 ↔ 계약 타입 `CellValue` 태그드 정합, (3) `tests/core/gate-a6.test.ts` amending `r11New`에 XLSX 신규 17함수 추가(통합 최소 수정, 생성기 재생성 시 흡수 요청), (4) `functionVersion '1.0.0'` ↔ `CONTRACT_VERSION '1.1.0'` 표기 정책.
> - 상세: `docs/engineering-b/wo-r11-b-integrate/IMPLEMENTATION_REPORT.md`, 증빙 `docs/engineering-b/wo-r11-b-integrate/evidence/perf-session-r11-integrate*.json`.
