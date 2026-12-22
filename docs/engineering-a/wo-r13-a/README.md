# WO-R13-A — Pickle A / Common Engine & Document Engineering (R1.3)

- Order: `HyangDan2/PKPilot0026#76` — `[WO-PK0026-R13-0001] R1.3 Minimum Office Workbench Renewal` §1
- Branch: `feat/r13-a-engine` · base: `beta@acf194da6d46b0f2c3426d0470e223d8966a5405`
- Contract: **v1.3.0** (`amending`, R1.3-RC1) — additive 12 functions → **118** (PPTX 51 · DOCX 42 · XLSX 25)
- R1.0–R1.2 frozen history preserved; no existing function ID, required field, error code, revision or ref format changed.

## 1. 현행 R1.2 역량 매트릭스 (§0 Minimum Office 대비)

분류: `existing`(R1.2 그대로 존재) · `hidden`(엔진에는 있으나 UI 노출 없음 — B 연동 몫) · `missing`(R1.3 신규 구현) · `unsafe`(안전 왕복 불가 — 명시 거절 또는 보존 후 보고).

### XLSX

| §0 요구 | 분류 | 코드 근거 |
| --- | --- | --- |
| 시트 탭/목록 | existing | `xlsx.sheet.list` — `packages/xlsx/src/session.ts` (`applyListSheets`) |
| 그리드 읽기·수식 바 | existing | `xlsx.sheet.read` — `applySheetRead` / `browser/reader.ts` |
| 셀·범위 선택 | hidden | 엔진 연산 없음(UI 선택 상태) — `xlsx.range.set/clear/style`가 범위 주소 계약 |
| 값·수식 편집 | existing | `xlsx.cell.set` · `xlsx.range.set` — `applyCellSet`/`applyRangeSet` (`browser/range.ts`) |
| 기본 서식(폰트/숫자/정렬/채우기) | existing | `xlsx.range.style` — `CellStylePatch`(bold/italic/underline/color/fill/numFmt/align) `packages/contracts/src/xlsx-functions.ts` |
| 테두리 서식 | missing(미지원 유지) | `CellStylePatch`에 border 없음 — 원본 셀 스타일 보존(외과 패치) |
| 병합 | existing | `xlsx.range.merge/unmerge` — `browser/range.ts` |
| 행·열 삽입/삭제 | **missing → 구현** | R1.3 `xlsx.rows.insert/delete` · `xlsx.cols.insert/delete` — `browser/structure-shift.ts`, `session.ts#applyStructureShift` |
| 시트 생성/이름변경/삭제 | existing | `xlsx.sheet.add/rename/remove` — `applySheetAdd/Rename/Remove`, `browser/package.ts` |
| undo/redo·트랜잭션·배치 | existing | `xlsx.history.*` · `xlsx.transaction.*` · `xlsx.batch.execute` (`DocumentKernel`/`TransactionManager`) |
| 표·조건부 서식·데이터 유효성 등 보존 블록이 있는 시트의 행·열 이동 | **unsafe → 명시 거절** | `assertStructureShiftSafe` — `UNSUPPORTED_FEATURE` (`unsupported-sheet-feature`/`unsupported-cross-sheet-reference`) |

### PPTX

| §0 요구 | 분류 | 코드 근거 |
| --- | --- | --- |
| 슬라이드 썸네일/탐색·순서 | existing | `pptx.slide.inspect` · `pptx.slide.move` — `packages/pptx/src/document.ts` |
| 슬라이드 생성/삭제/복제 | existing | `pptx.slide.add/delete/duplicate` |
| 텍스트 상자 추가/편집/삭제/이동/크기 | existing | `pptx.shape.addTextBox` · `pptx.shape.setText` · `pptx.text.edit` · `pptx.paragraph.*` · `pptx.shape.delete` · `pptx.shape.setGeometry` |
| 기본 도형 추가 | **missing → 구현** | R1.3 `pptx.shape.add` — `packages/opc/src/ppt-format-ops.ts#appendShape` (prst 9종) |
| 채우기 | **missing → 구현** | R1.3 `pptx.shape.setFill` — `setShapeFillInXml` (solid/none; 그라데이션·패턴·그림 채우기는 보존 후 보고) |
| 선 | **missing → 구현** | R1.3 `pptx.shape.setLine` — `setShapeLineInXml` (color/widthPt/none) |
| 텍스트 서식(폰트/크기/굵기/색/정렬) | **missing → 구현** | R1.3 `pptx.text.format` — `formatShapeTextInXml` (문단 정렬·런 rPr) |
| 도형 z-order·복제 | existing | `pptx.shape.setZOrder` · `pptx.shape.duplicate` |
| mixed run·비대상 객체·관계 보존 | existing | 파트 외과 패치(`setXml`), `meta.changedParts` 밖 바이트 동일 |
| undo/redo·트랜잭션·배치 | existing | `pptx.history.*` · `pptx.transaction.*` · `pptx.batch.execute` |

### DOCX

| §0 요구 | 분류 | 코드 근거 |
| --- | --- | --- |
| 페이지 크기/여백/방향 | existing | `docx.section.inspect` · `docx.section.setPage` — `packages/docx/src/document.ts` |
| 섹션·다단·페이지 번호 | existing | `docx.section.setColumns` · `docx.section.setPageNumbering` |
| 페이지 나누기 | **missing → 구현** | R1.3 `docx.pageBreak.insert` — `packages/opc/src/docx-format-ops.ts#insertDocxPageBreak` |
| 문단 텍스트 편집/삽입/삭제 | existing | `docx.paragraph.insert/delete/setText` · `docx.text.set` · `docx.text.edit` · `docx.paragraph.split/merge` |
| 폰트/크기/스타일/정렬 | **missing → 구현** | R1.3 `docx.paragraph.format` — `formatDocxParagraphInXml` (정렬·pStyle·rFonts/sz/b/i/u/color) |
| 표 셀 편집·행 삽입/삭제 | existing | `docx.table.setCellText/insertRow/deleteRow` |
| 표 열 삽입/삭제 | **missing → 구현** | R1.3 `docx.table.insertColumn/deleteColumn` — `docxInsertTableColumn`/`docxDeleteTableColumn` |
| 병합 셀(gridSpan/vMerge) 표의 열 편집 | **unsafe → 명시 거절** | `tableGridInfo` → `UNSUPPORTED_FEATURE` (`merged-cells`/`missing-grid`/`irregular-row`) |
| 머리글·바닥글 | existing | `docx.headerFooter.inspect/setText/create/remove` |
| mixed run·표 구조·비관련 파트 보존 | existing | `setXml` 외과 패치 + `changedParts` 계약 |
| undo/redo·트랜잭션·배치 | existing | `docx.history.*` · `docx.transaction.*` · `docx.batch.execute` |

## 2. R1.3 신규 연산 계약 (additive, 함수 버전 `1.0.0`)

| Function ID | 입력 스키마 | 요청 요약 | 출력 값 |
| --- | --- | --- | --- |
| `xlsx.rows.insert` | `xlsx.rows.insert/input@1` | `{ sheet, at(1-based), count?=1 }` | `{ sheet, kind:'rows', op:'insert', at, count, movedCells, removedCells, formulaCells, merges, changedParts }` |
| `xlsx.rows.delete` | `xlsx.rows.delete/input@1` | `{ sheet, at, count? }` | 동일(`op:'delete'`) |
| `xlsx.cols.insert` | `xlsx.cols.insert/input@1` | `{ sheet, at(1-based), count? }` | `kind:'cols'` |
| `xlsx.cols.delete` | `xlsx.cols.delete/input@1` | `{ sheet, at, count? }` | `kind:'cols'` |
| `pptx.shape.add` | `pptx.shape.add/input@1` | `{ slideIndex, prst, x, y, cx, cy, rotation?, name?, text?, paragraphs?, fill?, line? }` | ShapeRefValue `{ slideIndex, partName, shapeId, ref }` |
| `pptx.shape.setFill` | `pptx.shape.setFill/input@1` | `{ slideIndex?/shapeId?/ref?, fill:{kind:'solid',color}|{kind:'none'} }` | ShapeFormatValue `{ ...ref, changed }` |
| `pptx.shape.setLine` | `pptx.shape.setLine/input@1` | `{ 대상, line:{color?, widthPt?, none?} }` | ShapeFormatValue |
| `pptx.text.format` | `pptx.text.format/input@1` | `{ 대상, paragraphIndex?, runIndex?, align?, fontSizePt?, bold?, italic?, underline?, color?, fontFamily? }` | `{ ...ref, changed, paragraphs, runs }` |
| `docx.paragraph.format` | `docx.paragraph.format/input@1` | `{ index?/ref?, align?, styleId?, fontFamily?, fontSizePt?, bold?, italic?, underline?, color? }` | `{ partName, index, changed, runs }` |
| `docx.pageBreak.insert` | `docx.pageBreak.insert/input@1` | `{ index? }` (없으면 본문 끝) | `{ partName, index, changed }` |
| `docx.table.insertColumn` | `docx.table.insertColumn/input@1` | `{ table?/ref?, at?, templateCol? }` (oneOf 주소/ref) | `{ table, cols }` |
| `docx.table.deleteColumn` | `docx.table.deleteColumn/input@1` | `{ table?/ref?, col }` (oneOf 주소/ref) | `{ table, cols, deleted }` |

### 의미론·안전 실패

- **XLSX 참조 변환**: 삽입은 `>= at` 좌표 이동(범위가 경계를 가로지르면 확장), 삭제는 삭제 구간 안 단일 참조 → `#REF!`, 걸친 범위는 축소, 남는 영역 없으면 `#REF!`. `$` 절대 표시는 유지(엑셀과 동일). 시트 한정(`Sheet!A1`, `'시트 이름'!A1:B2`)은 모든 시트 수식에 적용, 비한정 참조는 그 셀의 시트가 대상일 때만 적용. 문자열 리터럴·함수 이름 무시. 병합 범위·`columns`(너비/숨김) 모델도 이동. `calcChain.xml`은 제거 후 `unsupported{feature:'calcChain'}` 보고.
- **XLSX 명시 거절(`UNSUPPORTED_FEATURE`, 문서 무변경)**: 대상 시트에 `tableParts|conditionalFormatting|dataValidations|autoFilter|hyperlinks|drawing|legacyDrawing|oleObjects|controls|extLst|sheetProtection|protectedRanges|rowBreaks|colBreaks` 중 하나, 다른 시트의 보존 블록이 대상 시트를 참조, 차트·피벗·표·외부 링크 파트가 대상 시트를 참조, `workbook.xml` definedName이 대상 시트를 참조.
- **PPTX**: `shape.add`는 `p:sp` 신규(도형 id는 슬라이드 max+1), `prst` 9종(`rect, roundRect, ellipse, triangle, diamond, pentagon, hexagon, rightArrow, line`). `setFill`/`setLine`은 `shape·connector`만, 그림·표·그룹은 `UNSUPPORTED_FEATURE`. `text.format`은 `runIndex`를 주면 `paragraphIndex` 필수, 없는 문단/런은 `TARGET_NOT_FOUND`, 잘못된 색은 `INVALID_REQUEST`.
- **DOCX**: `paragraph.format`은 `ref`와 `index` 중 하나만(둘 다/없으면 `INVALID_REQUEST`), `styleId`·`color`는 `null`로 제거 가능. `table.insertColumn/deleteColumn`은 `w:tblGrid`와 모든 행의 `w:tc`를 함께 바꾸며 병합(gridSpan/vMerge)·그리드 누락·비정형 행은 `UNSUPPORTED_FEATURE`, 마지막 열 삭제는 `INVALID_REQUEST`, 범위 밖 열은 `TARGET_NOT_FOUND`.
- **undo/redo·트랜잭션·배치**: 모든 신규 함수가 기존 `DocumentKernel`·`TransactionManager`·`executeKernelBatch` 경로를 그대로 탄다. 새 상태 저장소 없음.

## 3. 픽스처·검증

- 대표 소형 픽스처: `fixtures/xlsx/r13-structure-small.xlsx` (신규) · `fixtures/pptx/base-deck.pptx` · `fixtures/docx/base-report.docx`
- 테스트: `packages/xlsx/test/r13-structure-shift.test.ts`(7) · `packages/pptx/test/r13-shape-format.test.ts`(4) · `packages/docx/test/r13-format-table.test.ts`(7)
- 검증 내용: save/reopen 바이트 재열기 + `validate().ok`, `changedParts` 밖 파트 바이트 보존, 비대상 문단·표·헤더 보존, 수식 참조 무결성(`#REF!` 포함), undo/redo 바이트 왕복.
