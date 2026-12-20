# R1.1 B — XLSX 엔진 구현 보고 (Contract v1.1.0, 선행 API 비의존 파트)

- 작성: 2026-12-20, Pickle B (Workbench 및 Desktop · `packages/xlsx`)
- 이슈: `HyangDan2/PKPilot0026#63` — Acting PO Muse `[FINAL ORDER] Contract v1.1.0 구현 착수 최종 승인 — R1.1` (`#issuecomment-7887858525`)
- 기준선: `beta@d0feb1b186cbf23482caf620467a84bd55ca5ca9`
- 브랜치: `feat/r11-b-xlsx-engine` (기존 PR `#64` 브랜치 `feat/r11-b-indep-d3-d4-ime`는 건드리지 않음)
- 구현 커밋: `6e79ff58f6501cc445aba2d8cc357522d880d178`
- 이 문서 커밋에서 추가 기록·보고 내용을 정리한다(PR은 브랜치 푸시 후 Draft로 생성, 아래 §6).

**한눈 요약**: `packages/xlsx`를 공용 `DocumentKernel`+`TransactionManager`+`executeKernelBatch` 위로 올리고, R1.1 신규 17함수(범위 5·시트 구조 3·히스토리/트랜잭션/배치 9)와 `xlsx.cell.set` 외과 경로 정렬, 표 머리글 동기화(Acting PO 판정 2번), D-6/L-1 시트 구조 교정, `afterRestore` 재파싱을 구현했다. `packages/contracts`·`core`·`pptx`·`docx`·`apps/cli`·`adapters/mcp`·`docs/release`·`docs/engineering-a`·`.github/workflows/*`는 수정하지 않았다. 계약 연동(20함수 등록·매니페스트·CLI/MCP·D-7/D-8 옵션)은 구조적 선택 타입 브리지로 분리해 A의 `feat/r11-a-contract-engine` 랜딩 후 코드 수정 없이 연결되게 했다.

---

## 1. 구현 항목별 결과

### 1.1 `packages/xlsx` 외과 경로 정렬 · `xlsx.cell.set` 결함 제거 (완료)

| 항목 | 결과 |
| --- | --- |
| 구현 기반 | `XlsxDocument`가 매 실행에서 `workbookPackageFromParts(parts)` + `withBaseFingerprints` → `buildWorkbookPackageParts`(= `exportWorkbookPackage` 핵심을 순수 함수로 분리, `patchWorksheetXml`·`StylesPatcher`·`recalculateWorkbook` 포함) → 바뀐 파트만 `OoxmlPackage.parts`에 반영. ZIP 압축은 커널이 `backend.save() = pkg.save()`로 수행. |
| `sharedStrings.xml` 재번호 결함 제거 | 다시 쓴 시트의 문자열은 `inlineStr`로 쓰고 `xl/sharedStrings.xml`은 어떤 `xlsx.range.*`/`xlsx.cell.set` 호출에서도 쓰지 않는다(`changedParts` 미포함, 다른 시트 `t="s"` 인덱스 불변). `browser-workbook.xlsx` 시트0 편집 후 시트1(`메모`)·`sharedStrings.xml` 바이트 동일, 재개방 문자열 정상 — `packages/xlsx/test/xlsx-contract-r11.test.ts`. |
| 비대상 시트 바이트 보존 | `preservedSheetParts`·`changedParts` 밖 파트 바이트 동일(CC-03). `xl/styles.xml`은 서식 변경이 없으면 바이트 불변. |
| `StylesPatcher` append-only | 기존 `<cellXfs>` 항목이 새 파일의 접두 그대로 남는다(`borderId=0` xf 재사용, 새 xf만 뒤에 추가). |
| `calcChain.xml` 제거 + `fullCalcOnLoad="1"` + 보고 | 수식 시트 재작성 **또는** 시트 구조 변경 시 `xl/calcChain.xml` 제거, 관계·`[Content_Types].xml` Override 정리, `workbook.xml` `calcPr@fullCalcOnLoad="1"` 보장, `meta.unsupported {feature:'calcChain', partName:'xl/calcChain.xml', action:'ignored', detail:…}` 추가. |
| `conditionalFormatting`/`dataValidation` 보고 정비 | 시트 파트 외과 패치로 실제 보존되므로 `action:'preserved'`, 문구 정비(`XLSX_CAPABILITY.preserves`도 `preserved-untouched`로 정비). |
| `xlsx.cell.set` 정규화 | `kind:'formula'`의 `formula`를 `normalizeFormula`(선행 `=` 제거)로 정규화, 빈 수식 `INVALID_REQUEST`, `kind:'error'` `UNSUPPORTED_VALUE`. 기존 입력 스키마·함수 ID·출력 모양 불변. |
| G04 테스트 갱신 | `packages/xlsx/test/g04-changed-parts.test.ts`를 새 규칙(첫 문자열 쓰기 → 시트 파트만 변경, `inlineStr`, sharedStrings 미생성)으로 갱신(B 공동 확인 §2.1(3) 명시). |

### 1.2 신규 17함수 · 카탈로그 20 · manifest (완료)

- `packages/xlsx/src/schemas.ts`: 입력/출력 스키마 20함수분, `XLSX_FUNCTIONS`(20개 `FunctionRegistryEntry`), `XLSX_INPUT_SCHEMAS`/`XLSX_OUTPUT_SCHEMAS`, `XLSX_CATALOG_FUNCTION_IDS`.
- `packages/xlsx/src/manifest.ts`: `XLSX_MANIFEST_SOURCE` · `XLSX_MANIFEST = buildFormatManifest(...)` · `validateXlsxManifest()` — `packages/core#buildFormatManifest` 재사용(코어 변경 없음), 20함수 전부 입력 스키마 `materialized:true`·출력 `/output@1`·`part-preserving`·errorCodes 11종 이내.
- **`XLSX_FUNCTION_IDS` 전환 게이트(중요)**: R1.0 Gate A6(`tests/core/gate-a6.test.ts`)가 계약 v1.0.0에서 `XLSX_FUNCTION_IDS` 길이 3과 Capability Matrix의 3함수만 기대한다. 무회귀를 위해 계약 버전 분기 1곳으로 두었다 — `CONTRACT_VERSION === '1.0.0'`이면 R1.0 3함수, A가 `'1.1.0'`으로 올리면 카탈로그 20함수 전체. (현재 브랜치에서 기준선 660/660 무회귀 확인.)

| 함수 | 요약 |
| --- | --- |
| `xlsx.range.set` | 타입 `CellValue[][]`, 범위 크기 정확 일치, 100,000셀 초과 `LIMIT_EXCEEDED`, 요청 JSON 1 MiB 초과 `INVALID_REQUEST`, 병합 슬레이브 skip(`skipped`), 같은 값 No-op(`cells:0`, `changedParts:[]`), 기존 서식·메모 유지. 병합 슬레이브뿐이면 No-op. |
| `xlsx.range.clear` | `what: 'all'(기본) | 'contents' | 'styles'`, 메모 유지, 슬레이브 skip, 이미 빈 셀 No-op. |
| `xlsx.range.style` | `CellStylePatch` 7필드 parity(`bold·italic·underline·color·fill·numFmt·align`), `align`에 `'general'` 포함(null과 같은 해제), 추가 필드 스키마 거부, 생략=유지/`null`=해제, 같은 패치 No-op. C1/C7/C8 확장 없음. |
| `xlsx.range.merge` / `unmerge` | 단일 셀·기존 병합 겹침 `INVALID_REQUEST`, 슬레이브 값·서식 비움(앵커 유지). `unmerge`는 겹치는 병합 전부 해제, 없으면 No-op(`removed:[]`) — 기존 명령 `no-merge` 오류와의 차이는 ENGINE_API에 A가 명시 예정. |
| `xlsx.sheet.add` | `index` 중간 삽입 지원(끝 추가 기본), `sheetId` 최댓값+1, 자동 번호·금지문자 정리·31자 절단, 범위 밖 index `INVALID_REQUEST`. |
| `xlsx.sheet.rename` | `validateSheetName` 규칙 위반 `INVALID_REQUEST`, 같은 이름 No-op, 대상 없음 `TARGET_NOT_FOUND`. 시트 파트·r:id·rels·차트 불변, `workbook.xml`+`app.xml`만 갱신. |
| `xlsx.sheet.remove` | 마지막 시트 `INVALID_REQUEST`, 대상 없음 `TARGET_NOT_FOUND`. 시트 파트+`.rels` 제거, 파생 파트는 보존, §1.4 교정·보고 수행. |
| `xlsx.history.undo/redo/state` | `DocumentKernel.undo/redo/historyState` 그대로. 되돌릴 것 없음 → `UndoRedoResult{ok:false, error.code:'INVALID_REQUEST'}`. |
| `xlsx.transaction.begin/apply/commit/abort/status` | `TransactionManager` 그대로 — apply 스테이징만, 실패 시 이전 스테이징 보존, commit 전체 1 Undo 단위(변경 0이면 `undoPointCreated:false`), abort 시작 스냅샷 복원(파트+모델 재파싱). 중첩(트랜잭션/배치/히스토리) `INVALID_REQUEST`. `status` 출력은 `oneOf [TransactionStatus, {transactions:[…]}]` 단일 계약 고정(PPTX `{transactions}` 패턴과 동일). |
| `xlsx.batch.execute` | `executeKernelBatch` 그대로 — `all-or-nothing` 실패 시 롤백·`skipped` 보고, `best-effort` 부분 커밋, `conflictScope:'object'`는 범위를 셀 주소로 펼쳐 겹치면 `BATCH_CONFLICT`(예: `A1:B2` vs `B2:C3`), `'part'`는 시트/워크북 파트 키, 커밋 1 Undo 단위. |

### 1.3 표(table) 머리글 동기화 — Acting PO 판정 2번 (완료, 필수)

- `packages/xlsx/src/browser/table-patch.ts` 신설 — `xlsx.range.set`·`xlsx.range.clear`·`xlsx.cell.set`가 표의 머리글 행(`headerRowCount>=1`, `ref` 첫 행)과 교차하면 그 시트의 `xl/tables/tableN.xml` `tableColumn@name`을 새 머리글 텍스트로 동기화하고 표 파트를 `changedParts`에 포함한다(거부하지 않음, 기존 UI 파리티).
- **빈 값·중복 결정 보정**: 머리글 텍스트 trim, 빈 값 → `Column<열번호>`(1-based 시트 절대 열 번호), 이미 쓴 이름과 대소문자 무시 중복 → `Column<열번호>`, 그것도 중복이면 `Column<열번호>_2`, `_3`… 로 유일화.
- 변경 범위가 머리글 행과 교차하지 않으면 표 파트는 **바이트 불변**(`changedParts` 미포함).
- 표 XML의 `ref`·`autoFilter`·`tableStyleInfo` 등 나머지 바이트는 보존하고 `tableColumn` 태그의 `name` 속성만 고친다.
- 테스트: 동기화·빈 값(`Column3`)·중복(`Column2`)·`range.clear` 머리글 비움(`Column1`)·머리글 밖 범위 바이트 불변·`xlsx.cell.set` 동기화·재개방(`listTables`/모델 머리글 일치) — `packages/xlsx/test/xlsx-contract-r11.test.ts`.
- 표 XML을 해석할 수 없는 비정상 표만 `meta.unsupported {feature:'table.headerCell', action:'ignored', detail}`로 보고(정상 표는 절대 보고-생략하지 않음).

### 1.4 D-6 / L-1 시트 구조 교정 (완료, 필수)

- `packages/xlsx/src/browser/workbook-structure.ts` 신설 — `applyWorkbookStructureFixes(originalWorkbookXml, oldRefs, newRefs)`:
  - 옛 시트 i → 새 목록에서 같은 `partName`의 위치로 매핑(없으면 -1 = 삭제).
  - `<definedName>`: `localSheetId`가 삭제 시트(-1)면 **제거**, 뒤 인덱스는 -1 재매핑, 삽입 시 +1. 매핑이 항등이면(rename·내용 편집) `definedNames`·`workbookView`를 건드리지 않는다.
  - `<workbookView activeTab firstSheet>`: 새 인덱스로 이동, 삭제 시트를 가리켰으면 같은 위치의 다음 시트(없으면 마지막)로 클램프. 전역 이름(no `localSheetId`)은 삭제하지 않는다.
  - `<sheets>` 밖은 부분 패치(전면 재작성 아님).
- `addSheetToPackage(pkg, name, index?)` 확장(중간 삽입), `sheet.remove`는 `definedNames` 교정·`activeTab/firstSheet` 클램프·`docProps/app.xml` 제목·workbook rels·`[Content_Types].xml` Override 제거를 같은 패스에서 처리.
- **보고 규칙(`meta.unsupported`)**:
  - `sheet.formulaReference` (`action:'ignored'`, `partName:'xl/workbook.xml'`) — `packages/xlsx/src/browser/reference-scan.ts`가 시트 XML `<f>`/`<formula>`, `workbook.xml` `<definedName>`, `xl/charts/*.xml` `<c:f>`에서 옛/삭제 시트명 토큰(대소문자 무시, `'이름'!`·식별자 `이름!`, 문자열 리터럴 제외)을 정규식 수준으로 세어 `detail: "시트 이름 참조 N건(시트 수식 a, definedNames b, 차트 c, 조건부·유효성 d)은 갱신하지 않았다 — #REF! 또는 미해결 참조가 될 수 있음(R1.2)"`(삭제는 "삭제한 시트 참조 …"). **0건이면 항목 없음.**
  - `sheet.orphanedParts` (`action:'preserved'`, `partName:<삭제 시트 파트>`) — 시트 rels를 따라 그리기·차트 등 파생 파트를 모아 `detail: "삭제한 시트의 파생 파트 N개 보존: …"`. 파생 파트는 삭제하지 않고 패키지에 보존(다른 시트와 공유 가능).
  - `externalLink` (`action:'preserved'`, `partName:'xl/externalLinks/externalLinkN.xml'`) — add/rename/remove 성공 시. 파트·rels·`workbook.xml.rels` 외부 참조 관계는 바이트 그대로 보존.
- 테스트: `packages/xlsx/test/xlsx-structure-l1.test.ts` — index 0 삽입(`localSheetId` 0→1/1→2, `activeTab/firstSheet` 0→1, 파트·ContentTypes·app.xml 갱신, 기존 시트 바이트 보존), 끝 추가·자동 번호, rename(참조 0건 무보고 / definedNames 5+시트 수식 1 / 차트 3), remove(뒤 시트 삭제 시 해당 `localSheetId` 제거·나머지 유지, 앞 시트 삭제 시 1→0 재매핑·activeTab 1→0·전역 이름 유지+보고), 고아 파트(chart/drawing 보존·보고), externalLink, last sheet/missing 오류. 단일 `SheetPartRef` 기반이라 2시트 픽스처(`11-defined-names.xlsx`+`둘` 시트)를 테스트에서 결정적으로 구성.

### 1.5 `afterRestore` 재파싱 · stale 구조화 실패 (완료)

- `packages/xlsx/src/browser/reader.ts`: `readWorkbookFromParts(parts, mainPart)` 신설 — ZIP 재압축·전개 없이 파트 맵에서 바로 파싱(`readXlsxSync`와 같은 파서 본체 공유).
- `packages/xlsx/src/kernel-adapter.ts`: `XlsxModelCache` — `DocumentKernel` 백엔드 `afterRestore`에서 `pkg.reindex()` + `restoreFromParts()`. ① 지역 변수로 파싱 성공했을 때만 모델 교체 ② 실패해도 예외를 밖으로 던지지 않고(커널 `restore()`가 예외를 잡지 않음) `stale=true`만 세운다. 세션의 `execute`/`run`/`setCellValue`/`readUsedRange` 시작에서 stale을 확인해 `xlsxStaleModelFailure()`로 구조화 `INVALID_PACKAGE`(`details.reason:'model-stale'`) 실패 봉투를 돌려준다.
- undo/redo/transaction abort 뒤 모델이 파트에서 정확히 복원(시트 추가 취소까지) — 테스트 고정. `XlsxModelCache` 실패 경로·stale 실패 봉투 단위 테스트 고정.

### 1.6 계약 연동 경계 — A 랜딩 후 바로 꽂히는 내부 인터페이스 (분리·문서화 완료)

`packages/xlsx/src/kernel-adapter.ts`에 A의 `feat/r11-a-contract-engine` 표면을 **구조적 선택 타입**으로 분리했다(현재 beta에서는 JS가 모르는 키를 무시하고 동작):

| A 표면 (REV.01 §5.1 / REV.01-A) | B 측 어댑터 | 현재(beta) 동작 |
| --- | --- | --- |
| `OfficeCommand.history?: HistoryOptions` + `breakChain?` | `XlsxHistoryOptions`, `ExtendedCommand` | `execute()`가 `command.history`를 커널 옵션으로 전달(현재는 무시) |
| `DocumentKernel.execute(..., { history?, mutates? })` | `xlsxExecuteOptions(functionId, …)` | 읽기 4함수(`sheet.list`/`sheet.read`/`history.state`/`transaction.status`)에 `mutates:false` 전달(현재는 무시). 쓰기·트랜잭션·배치는 전달 없음 |
| `DocumentKernel.markSaved(revision?)` | `markXlsxKernelSaved()`, `XlsxDocument.markSaved(revision?)` 선택 메서드 | 커널에 있으면 호출, 없으면 `false`(가짜 스텁 없음) |
| `HistoryState`/`UndoRedoResult`/`HistoryStep` 선택 메타 | 커널 반환값 그대로 통과 | A 랜딩 시 자동 노출 |
| 20함수 등록·manifest·게이트·CLI/MCP/Capability Matrix | `XLSX_MANIFEST`/`validateXlsxManifest()`/`XLSX_FUNCTIONS`/`XLSX_CATALOG_FUNCTION_IDS`, `XLSX_FUNCTION_IDS` 버전 분기 | A가 `CONTRACT_VERSION='1.1.0'`으로 올리는 순간 `XLSX_FUNCTION_IDS` 20함수 노출. 생성기·게이트·증빙 갱신은 A 소유 |

### 1.7 Workbench 선행 준비 — D-1 정적 테스트 · `SnapshotHistory` 분석

- **D-1 정적 테스트 추가**: `tests/core/wo-r11-b-boundary.test.ts`(B 소유 신규 파일, A의 기존 gate 테스트 무수정). `apps/workbench/src`를 정적 파싱해 ① 엔진 내부 패키지(`@pkpilot0026/pptx|docx|opc`) 직접 import ② 상대 경로 `packages/` 직접 참조 ③ XLSX **편집** 함수 직접 import를 검사한다. 현재 위반은 허용 목록으로 고정해 **새 위반 0건**을 강제한다.
  - **현재 위반(전부 기존 R1.0 코드, R1.1 Workbench 전환 대상)**:
    - `apps/workbench/src/App.tsx` 12개: `addSheet`, `addSheetToPackage`, `clearRange`, `deleteSheetFromPackage`, `duplicateSheetInPackage`, `mergeRange`, `removeSheet`, `renameSheet`, `renameSheetInPackage`, `setCellInput`, `setRangeStyle`, `unmergeRange` → **B 소유 전환 항목** (`XlsxDocument.execute` 경유로 전환; 계약 20함수 등록·A 랜딩 후 Workbench 세션 배선과 함께).
    - `apps/workbench/src/lib/xlsx-save.ts` 1개: `setCellInput` → 저장 직전 flush 경로. 세션 커널 위 전환(B 소유).
    - `apps/workbench/src/lib/office.ts` 4개 소스(`import('@pkpilot0026/pptx')`·`docx`·`pptx/create`·`docx/create` — 타입 표기 + 동적 import 4회): R1.0 Office 어댑터가 `PptxDocument`/`DocxDocument`를 직접 생성 → **A 연동 협의 항목**(계약 `OfficeEngine`/세션 경계로 전환 여부 판단 필요). D-1 원래 정의(XLSX 편집 함수 금지) 범위 밖이라 보고에 분리.
  - `@pkpilot0026/opc` 직접 import: 0건.
- **`SnapshotHistory` 제거 분석**(현재 `apps/workbench/src/lib/history.ts` 정의 + `App.tsx` `historyRef` 사용 = 2파일, 늘어나면 테스트 실패):
  - 의존 관계: 단순 undo/redo/state는 beta의 `DocumentKernel.undo/redo/historyState`만으로 가능하지만, 실제 제거는 App.tsx의 XLSX 편집 동작 전체를 모델 직접 편집 → `XlsxDocument.execute`(계약 20함수)로 전환하는 **Workbench 세션 마이그레이션과 한 묶음**이다(선행 제거 가능한 독립 조각은 `history.ts`뿐, 실제 사용 제거 불가).
  - **A SHA 대기 부분(D-7)**: 저장 지점에서 열린 병합 체인 닫기(`DocumentKernel.markSaved`), `HistoryOptions.mergeKey/coalesce/breakChain`, `export()` 체인 닫힘. 이 표면 없이 `SnapshotHistory`를 먼저 걷어내면 IME 조합 1회 커밋=1 Undo(Q7)와 저장 후 첫 타이핑 분리(Q11)를 커널 히스토리로 보장할 수 없다.
  - 가짜 스텁은 넣지 않았다. 제거 완료 조건(참조 0건·편집 함수 직접 import 0건·XLSX Undo 1동작=1단계 E2E)은 Workbench 전환 커밋에서 이행한다.

### 1.8 D-8 성능 사전 측정 (`qa:perf:b` + 세션 커널 하네스)

- `docs/engineering-b/wo-r11-b-xlsx/perf-session.ts` 신설 — `XlsxDocument`(open→list→read→cell.set→range.set→undo→redo→export→reopen) 경로를 1회 워크오프 + 5회 측정 중앙값·heap 델타로 기록. `beta@d0feb1b`(baseline)와 구현 후(after)를 같은 스크립트로 측정했다.
- 증빙: `docs/engineering-b/wo-r11-b-xlsx/evidence/perf-session-{baseline,after}.json`, `perf-node-{before,after}.json`(WO-0004 `qa:perf:b` 사본; `docs/engineering-b/wo-0004/evidence/perf-node.json` 원본 증빙은 복원 유지).

**세션 커널 경로 전후(중앙값 ms, Node v24.11.0)**

| 픽스처(크기) | open | sheet.list | sheet.read | cell.set | range.set | undo | redo | export | reopen | heapΔ |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 01-minimal (4,983B) | 5.46→3.78 | 0.05→1.95 | 0.06→2.20 | 3.27→4.14 | —→3.59 | 0.02→4.26 | 0.01→4.37 | 3.92→**0.30** | 3.93→4.28 | -2.9MB→+0.6MB |
| 15-mixed-complex (8,934B) | 5.40→5.67 | 0.06→2.93 | 0.06→2.93 | 2.93→5.79 | —→5.83 | 0.02→6.26 | 0.01→6.69 | 1.45→**0.46** | 4.70→5.90 | +0.5MB→+2.9MB |
| 14-large-2000 (69,883B) | 154.9→152.3 | 0.72→**64.5** | 1.97→**64.4** | 53.3→**115.4** | —→115.1 | 0.99→173.3 | 1.00→170.8 | 24.2→**6.06** | 135.5→145.5 | -26.9MB→+51.5MB |
| synthetic-5000 (189KB) | 323.0→357.0 | 1.33→**135.9** | 5.79→**139.1** | 134.9→**289.8** | —→305.1 | 1.29→462.4 | 1.81→469.7 | 61.8→**16.84** | 334.5→393.0 | +55.4MB→+46.5MB |

- 해석(정직한 기록):
  - **export**는 모델 전체 재작성 → 커널이 이미 계산한 바이트 반환이 되어 대폭 감소(24.2→6.1ms, 61.8→16.8ms).
  - **읽기·쓰기 지연 증가의 주원인**은 beta `DocumentKernel.execute`가 **읽기 포함 모든 호출**에서 전 파트 스냅샷·전 파트 SHA-256(`digestParts` 2회)·`backend.validate()`(전 XML 파트 `validatePackage`)·변경 시 `backend.save()`(전 ZIP 재압축)를 수행하기 때문이다. `xlsx.sheet.list`가 2,000행 문서에서 0.72→64.5ms로 오른 것이 이를 직접 보여준다. 세션 쓰기 자체(외과 패치)는 이전 모델 전체 `writeXlsxParts` 경로보다 가볍다.
  - A의 `KernelOperation.mutates?: boolean`(REV.01-A D-8)이 랜딩하면 B 어댑터는 이미 읽기 4함수에 `mutates:false`를 넘기고 있어 **읽기 비용이 즉시 제거**된다(추가 코드 수정 0). 쓰기 경로의 `validate()`·전 ZIP `save()` 비용은 코어 소유 최적화(스냅샷/digest 축약·validate 범위) 또는 후보 전 재측정이 필요하다 — **D-8 잔여 항목으로 보고**(현재 후보 아님, `rc-frozen` 전 수치 비교 필요).
  - 메모리: heapΔ는 GC 미강제 측정으로 변동 폭이 크다(음수 값은 직전 사이클 GC). 추세 해석은 A 랜딩·후보 게이트 재측정에서 확정한다.

**패키지 경로 `qa:perf:b` (WO-0004 `perf-harness.ts`) 전후 — 회귀 없음**

| 픽스처 | import | discovery | command | export | reopen |
| --- | --- | --- | --- | --- | --- |
| 01-minimal | 1.63→2.07 | 0.08→0.06 | 0.03→0.02 | 3.96→3.71 | 1.45→1.85 |
| 15-mixed-complex | 2.12→2.22 | 0.20→0.18 | 0.02→0.02 | 4.85→5.15 | 2.19→2.21 |
| 14-large-2000 | 88.6→90.0 | 0.73→0.72 | 0.15→0.15 | 142.9→145.4 | 86.1→83.9 |
| synthetic-5000 | 201.9→217.6 | 1.35→1.29 | 0.48→0.33 | 369.0→369.3 | 225.5→237.1 |

---

## 2. 검증 표

| # | 검증 | 명령 | 결과(실행 수치) | 상태 |
| --- | --- | --- | --- | --- |
| 1 | 기준선 회귀 Unit (Vitest) | `npx vitest run` (구현 후) | **PASS 696/696 (57 files)** — 기준선 660/660 + 신규 36(계약 19·구조 13·경계 4), 실패·건너뜀 0. `tests/core/gate-a6.test.ts` 포함 통과 | PASS |
| 2 | 패키지 타입 검사 | `npm run typecheck:packages` (`tsc -b packages/tsconfig.json`) | exit 0 | PASS |
| 3 | 전체 타입 검사 | `npm run typecheck` (packages·node·apps·adapters·cli) | exit 0 (Node v24.11.0; `apps/workbench`는 `@vitejs/plugin-react`를 workspace nested `node_modules`로 해석) | PASS |
| 4 | Workbench 빌드 | `npm run build` | `vite build` exit 0, `✓ built in 693ms` | PASS |
| 5 | 릴리스 매니페스트 점검 | `npm run qa:release-manifest` (`verify-release-manifest.mjs`) | 기준선 checkout과 동일한 단일-ref 환경: **PASS 10/13 · SKIP 3 · FAIL 0** → PASS (`docs/release/*` 무변경). 참고: 감사 SHA `d942f76` 객체가 있는 전체 브랜치 fetch 상태에서는 기존 도구 `C13`이 FAIL(해당 SHA가 `origin/beta` 이력에 없고 `docs/wo-r10-hotfix-a-rc5-final-sha` 브랜치에만 있음) — pre-existing 저장소/도구 상태, A 소유 영역, 이번 변경과 무관 | PASS(기준선 동일) |
| 6 | 기준선 Manifest 13/13 | 위와 동일 — 작업 환경이 single-ref 클론이라 C11·C13 등 3건 SKIP(기준선 `pkp0026-r11-b` 워크트리도 동일하게 10/13·SKIP 3·FAIL 0) | SKIP 3 사유 기록 | 참고 |
| 7 | 성능 기준선·후 비교(D-8) | `npx tsx docs/engineering-b/wo-r11-b-xlsx/perf-session.ts baseline\|after`, `npx tsx docs/engineering-b/wo-0004/tools/perf-harness.ts` | §1.8 표·증빙 JSON | PASS(측정 완료) |
| 8 | Playwright E2E (`npm run test:e2e`) | — | 실행 안 함 | NOT RUN |
| 9 | OS 실제 한글 IME·Chromium IME CDP | — | 실행 안 함(UI 변경 없음, Q7은 별도 브랜치) | NOT RUN |
| 10 | G10 Desktop 실기(Windows x64/macOS arm64) | — | 실행 안 함 | NOT RUN |
| 11 | `qa:preservation:b` / `qa:ooxml:b` | — | 실행 안 함(후보 고정 전 A·PO 게이트에서) | NOT RUN |

- 실행 환경: Node `v24.11.0` (`/workspace/node/bin`), Linux x64, 2026-12-20 KST.
- 검증 커밋: 구현 `6e79ff58f6501cc445aba2d8cc357522d880d178` (baseline `d0feb1b186cbf23482caf620467a84bd55ca5ca9`).

---

## 3. 변경 파일 목록 (B 소유 범위만)

- 수정: `packages/xlsx/src/{schemas.ts,session.ts}`, `packages/xlsx/src/browser/{edit.ts,index.ts,package.ts,range.ts,reader.ts}`, `packages/xlsx/test/g04-changed-parts.test.ts`
- 신규: `packages/xlsx/src/kernel-adapter.ts`, `packages/xlsx/src/manifest.ts`, `packages/xlsx/src/browser/{workbook-structure.ts,reference-scan.ts,table-patch.ts}`, `packages/xlsx/test/{xlsx-contract-r11.test.ts,xlsx-structure-l1.test.ts}`, `tests/core/wo-r11-b-boundary.test.ts`, `docs/engineering-b/wo-r11-b-xlsx/*`
- 무변경 확인: `packages/contracts`, `packages/core`, `packages/pptx`, `packages/docx`, `packages/opc`, `apps/workbench`, `apps/cli`, `adapters/mcp`, `docs/release`, `docs/engineering-a`, `.github/workflows/*`, `CONTRACT_FREEZE`. `feat/r11-b-indep-d3-d4-ime`(PR #64) 무촉.

---

## 4. A(`feat/r11-a-contract-engine`) 랜딩 후 연결할 남은 작업

1. **계약 20함수·매니페스트 등록(A 소유)**: `CONTRACT_VERSION='1.1.0'` 전환 → `XLSX_FUNCTION_IDS`가 자동으로 20함수 노출(전환 게이트 1곳). `build-release-docs.ts` 생성기에서 `XLSX_MANIFEST`(현재 `xlsx:null`)·`CAPABILITY_MATRIX.md`(20함수·103)·`RELEASE_MANIFEST.json` 재생성, `gate-a6` 기대값(46/37/20=103, XLSX manifest 검증), `docs/engineering-a/wo-0006/evidence/xlsx-contract.json` 재생성(함수 카탈로그 20, `xlsx.cell.set` `meta.unsupported` 문구 정비 반영), `apps/cli`/`adapters/mcp` 자동 파생 확인. `tests/core/cli.test.ts`·`wo-r10-hotfix-a.test.ts` 픽스처 갱신은 A.
2. **D-7 저장 경계**: `HistoryOptions`(`label·targetRef·mergeKey·coalesce·breakChain`)·`DocumentKernel.markSaved`·`export()` 체인 닫힘 랜딩 → `XlsxDocument.markSaved()`(이미 연결)와 `xlsxExecuteOptions`의 `history` 전달이 자동 활성화. `HistoryState.undoLabel/redoLabel`·`UndoRedoResult.label/functionId/targetRef`는 커널 반환값 그대로 노출. Workbench 저장 성공 후 `markSaved()` 호출·blur/탭 전환 시 `breakChain:true` 전달은 Workbench 전환 커밋(B).
3. **D-8 읽기 최적화·후보 전 재측정**: `KernelOperation.mutates` 랜딩 후 `perf-session.ts` after 재실행(읽기 4함수 스냅샷·digest·validate 생략 확인). 쓰기 경로 `validate()`/전 ZIP `save()` 비용은 코어 소유 개선안 또는 수치 그대로 후보 게이트 보고(§1.8).
4. **Workbench 전환(B) — D-1 직접 import 제거·`SnapshotHistory` 최종 제거**: `App.tsx` 12개 + `xlsx-save.ts` 1개 직접 import를 `XlsxDocument.execute` 경유로 전환, `history.ts` `SnapshotHistory` 삭제, XLSX Undo 1동작=1단계 E2E(Q3·Q11), `office.ts` 4개 엔진 직접 import는 A와 계약 `OfficeEngine`/세션 경계 전환 협의 후 처리. `tests/core/wo-r11-b-boundary.test.ts` 허용 목록을 0건으로 갱신.
5. **계약 문구·EDI(A)**: `ENGINE_API.md`에 `xlsx.range.unmerge` No-op vs 기존 명령 `no-merge` 차이, `xlsx.range.style` 보존 한계(패치 셀은 `borderId=0` xf), `xlsx.sheet.rename` known limitation, `functionVersion '1.0.0' ↔ CONTRACT_VERSION '1.1.0'` 규칙 명시.
6. **후보 고정 전**: Playwright E2E(적정 Node/CI), `qa:ooxml:b`/`qa:preservation:b`, Duet 독립 QA, `rc-frozen` 전환 금지 유지(`CONTRACT_FREEZE` 미변경), `releaseReady:false`·G10 NOT RUN 유지.

---

## 5. 이슈 #63 보고 코멘트 초안 (메인/PO가 게시 여부 결정 — B는 코멘트하지 않음)

> **Pickle B — R1.1 XLSX 엔진 구현 중간 보고 (선행 API 비의존 파트 완결)**
> - 브랜치 `feat/r11-b-xlsx-engine` (base `beta@d0feb1b`), 구현 커밋 `6e79ff5`, PR Draft 생성. PR #64(`feat/r11-b-indep-d3-d4-ime`)는 병렬 유지.
> - 완료: XLSX 신규 17함수·카탈로그/manifest(20, `XLSX_FUNCTION_IDS`는 `CONTRACT_VERSION==='1.1.0'`에서 20 전환) / `DocumentKernel`+`TransactionManager`+`executeKernelBatch` 어댑터 / 외과 경로 정렬(`sharedStrings` 바이트 불변·`inlineStr`·append-only `StylesPatcher`·`calcChain` 제거+`fullCalcOnLoad`·`meta.unsupported`) / 표 머리글 동기화(빈 값·중복 `ColumnN` 보정, `changedParts` 포함, 재개방 테스트) / D-6·L-1(`definedNames@localSheetId` 재매핑·제거, `activeTab/firstSheet` 보정, `sheet.formulaReference`·`sheet.orphanedParts`·`externalLink` 보고) / `afterRestore` 파트 재파싱·stale 구조화 `INVALID_PACKAGE` / D-1 정적 테스트(기존 위반 allowlist 고정: App.tsx 12·xlsx-save.ts 1·office.ts 4소스) / `SnapshotHistory` 제거 의존 분석(D-7 A 랜딩 대기).
> - 검증: Vitest **696/696 PASS(57 files, 기준선 660+신규 36)**, `npm run typecheck` PASS, `npm run build` PASS, `qa:release-manifest` 기준선 환경 PASS(10/13·SKIP3·FAIL0). Playwright·OS IME·G10 Desktop NOT RUN.
> - D-8 사전 수치: `qa:perf:b` 패키지 경로 회귀 없음. 세션 커널 경로는 읽기·쓰기 지연이 증가(beta core가 매 execute마다 전 파트 스냅샷·digest·`validate()`·`save()` 수행; 2,000행 `sheet.list` 0.72→64.5ms, `cell.set` 53.3→115.4ms, export 24.2→6.1ms). `mutates:false`는 B 어댑터에 이미 연결돼 A 랜딩 시 읽기 비용 제거 — 쓰기 경로 비용은 D-8 잔여로 보고.
> - A(`feat/r11-a-contract-engine`) 푸시 후 연결 목록: 계약 20함수 등록·생성기/게이트/증빙, D-7 `markSaved`·`HistoryOptions`·`breakChain`, `mutates`, Workbench 세션 전환·`SnapshotHistory` 제거, `ENGINE_API` 문구.
