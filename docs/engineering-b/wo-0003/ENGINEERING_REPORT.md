# ENGINEERING REPORT — WO-0003B (Gate B3)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle B |
| 기준 (`beta`) | `a725e80` (WO-0003A Gate A3 + 문서 PR #20, `@pkpilot0026/contracts` v0.4.0) |
| 작업 브랜치 | `feat/wo-0003-b` |
| Gate | **B3** — XLSX 객체·보존(B301~B304), 프리뷰(B305~B307), Inspector·파라미터·이력(B308~B310), 배치(B311), Transaction/Undo/Redo(B312), 검증 표시(B313) |
| B 소유 변경 | `packages/xlsx`, `apps/workbench`, `fixtures/xlsx`, `tests/e2e`, `scripts/ooxml-oracle.ts`, `docs/engineering-b` |
| A 소유 변경 | **없음** — `packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/mcp` diff 0 |
| 계약 | v0.4.0 그대로 — 신규/비호환 변경 요청 없음 |

---

## 1. XLSX 엔진 — B301~B304

### 1.1 B302·B303: 시트 외과적 갱신 (`packages/xlsx/src/browser/sheet-patch.ts`)

WO-0002B까지 내용이 바뀐 시트는 모델에서 **통째로 다시 그렸다**. 모델이 표현하지 않는
조건부 서식·데이터 유효성·`extLst`·`drawing`·`oleObjects`·`controls`·`tableParts`·자동 필터·
인쇄 설정·행 높이가 그때 사라졌다.

이제 `exportWorkbookPackage`는 원본 시트 XML을 유지하고 **우리가 소유한 블록만** 교체한다.

| 구분 | 블록 | 처리 |
| --- | --- | --- |
| 소유(다시 씀) | `sheetPr`(tabColor), `dimension`, `sheetViews`(틀 고정), `cols`, `sheetData`, `mergeCells` | 모델에서 렌더 |
| 보존(원본 바이트 그대로) | `conditionalFormatting`, `dataValidations`, `extLst`(x14 포함), `drawing`, `oleObjects`, `controls`, `tableParts`, `hyperlinks`, `autoFilter`, `sheetProtection`, `pageSetup`, `printOptions`, `headerFooter`, `rowBreaks`, `colBreaks`, `ignoredErrors`, `sheetFormatPr`, `phoneticPr`, `picture`, `smartTags` 등 | 문자열 그대로 유지 |

세부 원칙:

1. **스키마 순서** — 새 블록은 ECMA-376 `CT_Worksheet` 시퀀스 위치에 삽입한다
   (`mergeCells` → `conditionalFormatting` → `dataValidations` → … → `drawing` → `oleObjects` → `controls` → `tableParts` → `extLst`).
   오라클이 이 순서를 실제로 검증한다(QA_REPORT §2).
2. **행·셀 속성 보존** — 모델 밖 속성(`ht`, `customHeight`, `hidden`, `outlineLevel`, `collapsed`, `s`, `customFormat`, 셀의 `cm`/`vm`)은 원본 `<row>`/`<c>`에서 뽑아 다시 붙인다.
3. **열 서식 보존** — `<cols>`는 원본 `col`(style·outlineLevel 등)을 열 단위로 펼친 뒤 모델의 `width`/`hidden`만 덮어쓰고 다시 병합한다.
4. **틀 고정** — `<sheetView>`의 나머지 속성(`showGridLines`, `zoomScale` 등)은 두고 `<pane>`·`<selection>`만 갱신/제거한다.
5. **해석 실패 시 정직하게** — 원본 시트 XML을 해석할 수 없으면 통째 재작성 대신 **원본을 유지하고 경고**를 남긴다(조용한 손실 방지).
6. **검증** — 저장 후 다시 연 바이트에서 보존 보고한 기능 수를 세고(`preservedFeaturesChecked`),
   `drawing`/`oleObject`/`control`/`tablePart`의 `r:id`를 시트 관계로 해석해 **대상 파트 존재**까지 확인한다
   (`preservedRelationshipTargets`). 하나라도 줄면 `verified:false` + diff.
7. `WorkbookPackage`에 `patched` 맵을 추가해 **기존 파트를 같은 이름으로 교체**할 수 있게 했다(B301 편집용).
   `created`(새 파트)와 분리되어 시트 파트·관계는 건드리지 않는다.

### 1.2 B301: 표·차트 객체 조회/편집 (`packages/xlsx/src/browser/objects.ts`)

- `inspectXlsxObjects(pkg)` — 표·차트·그림·OLE·컨트롤·피벗·메모·조건부 서식·데이터 유효성을
  파트/시트 관계까지 해석해 목록화한다(탐색기·검사기·명령 패널 공용).
- `listTables` — `table`의 name/displayName/ref/머리글·합계 행/열 이름/스타일.
- `listCharts` — `chartSpace`의 제목·차트 종류·시리즈(이름·범주·값 참조)·범례.
- `updateTable` — 이름·표시 이름·머리글/합계 행 수·스타일 이름. 이름 규칙(공백 불가·중복 불가)과
  범위 크기(머리글+합계 ≤ 행 수)를 강제하고, 합계 행 유무에 맞춰 `autoFilter` 범위를 다시 계산한다.
  **표 파트만** 바뀌고 시트 바이트는 동일하다.
- `setChartTitle` — `<c:title>`만 교체(종류·시리즈·축 보존), `autoTitleDeleted=0`.
- 지원 범위 밖(차트 종류·축·데이터 레이블·시리즈 값·표 열 구조·차트 추가/삭제)은
  인벤토리의 `unsupported`와 명령 상태(`partial`/`unsupported`)로 **명시**한다.

새 XLSX 명령 4종: `list-objects`, `table-update`, `chart-title`, `conditional-format`(보존 조회).
`edit-chart`는 "범위 밖"으로 남겨 사유를 표시한다.

### 1.3 B304: 골든 픽스처

`npm run poc:xlsx:advanced` → `fixtures/xlsx/advanced-workbook.xlsx`(+json 매니페스트), `large-workbook.xlsx`.

| 시트 | 담긴 실제 기능 |
| --- | --- |
| 조건부 | `conditionalFormatting` 2블록(cellIs·dataBar), `dataValidations`(목록), `autoFilter`, `hyperlinks`, `extLst`+`x14:conditionalFormattings`, 행 높이/숨김, 열 너비·서식 |
| 표 | 실제 `table` 파트(머리글+합계 행), `tableParts` 관계 |
| 개체 | `drawing`(그림+차트), `oleObjects`(임베디드 .bin), `controls`(폼 컨트롤 ctrlProps) |

대형 픽스처(1,200행 × 6열, 수식·틀 고정)는 B306 가상화 검증용이다.

---

## 2. 워크벤치 — B305~B313

### 2.1 B305 PPTX 프리뷰 (`components/PptxPreview.tsx`, `lib/preview.ts`)

- 슬라이드 크기는 `ppt/presentation.xml`의 `p:sldSz`를 읽는다(없으면 16:9 기본).
- 도형을 EMU→인치로 배치하고 슬라이드 비율에 맞춰 백분율 좌표로 그린다.
- 표는 `runs()`의 셀 정보로 실제 격자를 그린다. 그림·차트·그룹·커넥터는 **이름표가 붙은 상자**로
  그리고 "미리보기 미지원"을 표시한다(빈 칸으로 속이지 않는다). 위치 미지정 요소 수와 미지원 요약을 하단에 표기.
- 도형 클릭 → 탐색기 선택·검사기 연동(`Select Object`).

### 2.2 B306 고밀도 XLSX 그리드 (`components/Preview.tsx`)

- 240행 초과 시 **가상화**: 스크롤 위치 기준 창(window)만 렌더하고 위/아래 스페이서로 높이를 유지한다.
- 밀도 토글(보통 26px / 촘촘 20px), `--row-h` CSS 변수, `data-virtualized` 표기.
- 기존 셀 선택·드래그·Shift 확장·수식 표시·병합 렌더는 그대로다.

### 2.3 B307 DOCX 프리뷰 (`components/DocxPreview.tsx`)

- 본문 런을 문단·표 블록으로 조판해 A4 비율 페이지에 그린다(머리글/바닥글은 구역 탭).
- 그림·각주·메모는 본문 배치를 해석하지 않으므로 하단에 **미지원으로 명시**한다.

### 2.4 B308~B310

- **검사기(B308·B313)**: 객체 인벤토리 카드(표/차트/개체 수·이름·편집 가능 범위·미지원),
  검증 카드(패키지-모델 정렬, 재개방 검증, 구조, 되돌리기 깊이, 경고), Gate B3 카드.
- **동적 파라미터 폼(B309)**: 현재 선택(셀·범위·시트)에서 기본값을 채우고 "선택 사용" 버튼,
  `range`/`cell`/`number` 형식 검증(오류 시 실행 차단·인라인 메시지), 시트는 datalist.
- **실행 이력(B310)**: 상태·소요·시작 시각·요약·경고·오류 코드·결과 JSON, 결과 선택 유지.

### 2.5 B311 배치

- 명령 패널의 **배치 탭**: 단계 추가/순서 변경/삭제, 인자·요청 JSON, 원자성 선택,
  JSON 가져오기/내보내기, 단계별 OK/ERR/SKIP 결과.
- XLSX: `runCommand`를 순차 실행하고 시작 스냅샷으로 되돌린다(all-or-nothing). 구조 변경은
  패키지에도 같은 순서로 적용한다. 배치에서는 저장(아티팩트) 명령을 쓰지 않는다.
- PPTX·DOCX: 엔진 `*.batch.execute`에 그대로 위임한다(`conflictScope:'object'`). 엔진이
  `committed`·`skipped`·`results[]`를 돌려주고, 실패 시 문서는 시작 상태로 롤백된다.

### 2.6 B312 Transaction / Undo / Redo (`lib/history.ts`)

- **PPTX·DOCX**: A306 계약을 그대로 연결했다. 툴바 Undo/Redo → `*.history.undo|redo|state`,
  트랜잭션 바 → `*.transaction.begin|apply|commit|abort`. 트랜잭션 중 편집(런 텍스트 포함)은
  `transaction.apply`로 보내고, 커밋이 하나의 Undo 단위가 된다(깊이 100). 취소하면 시작 시점으로 복원된다.
- **XLSX**: A 엔진의 트랜잭션은 PPTX·DOCX에만 있으므로 워크벤치가 **문서 상태 스냅샷**(모델+패키지+편집 플래그)
  스택을 같은 `HistoryState` 모양으로 구현했다(깊이 100, 새 편집은 redo 스택 비움). 한계·근거는 문서에 명시.
- `B209`(Undo/Redo 차단)는 **해제**됐다.

### 2.7 UX / 레이아웃

- 탐색기·검사기 **리사이즈 핸들**(포인터 드래그, 168~420 / 220~480px, 더블클릭 초기화, localStorage 유지).
- 860px 이하에서는 탐색기·검사기가 **드로어**로 전환되고 배경 클릭으로 닫힌다(미리보기 유지).
- Hero 없음, 아이콘/텍스트 툴바 유지, 프리뷰 영역이 남는 공간을 차지한다(텍스트 런 표는 접기 가능).

---

## 3. 변경 파일

| 영역 | 파일 |
| --- | --- |
| XLSX 엔진 | `browser/sheet-patch.ts`(신규), `browser/objects.ts`(신규), `browser/package.ts`, `browser/writer.ts`, `browser/command.ts`, `browser/index.ts` |
| 픽스처·스크립트 | `poc/generate-advanced-fixtures.ts`(신규), `fixtures/xlsx/{advanced,large}-workbook.*`, `scripts/ooxml-oracle.ts` |
| 워크벤치 라이브러리 | `lib/{history,batch,preview}.ts`(신규), `lib/office.ts`, `lib/commands.ts` |
| 워크벤치 UI | `components/{PptxPreview,DocxPreview,BatchPanel}.tsx`(신규), `App.tsx`, `components/{Preview,OfficeDocumentView,CommandPanel,Inspector,Toolbar}.tsx`, `styles/app.css` |
| 테스트 | `packages/xlsx/test/advanced-preservation.test.ts`(신규), `tests/e2e/workbench-b3.spec.ts`(신규), 기존 E2E 2건 갱신 |
| 문서 | `docs/engineering-b/wo-0003/*` |

## 4. 알려진 한계

1. 재작성된 시트의 **리치 텍스트 런**(`<is><r>`)은 평문으로 합쳐진다(모델이 문자열만 보관). 값·서식은 보존.
2. 차트는 제목만 편집한다. 종류·축·데이터 레이블·시리즈 값은 보존만(임베디드 워크북 동기화 없음).
3. 표는 속성만 편집한다. 열 구조·범위 크기 변경은 거부한다.
4. 조건부 서식·데이터 유효성은 **조회·보존**만 한다(규칙 편집 API 없음).
5. DOCX 프리뷰의 그림·각주·메모는 본문 위치를 해석하지 않는다(명시 표기).
6. PPTX 그림은 미디어 바이트를 렌더하지 않는다(명시 상자).
7. XLSX Undo는 워크벤치 스냅샷이다(세션 밖·CLI 무관). PPTX·DOCX는 엔진 히스토리.
8. 실제 Excel·PowerPoint·Word 재열기 육안 확인과 Tauri WebView 검증은 이 환경에 앱이 없어
   하지 못했다 — 스키마 오라클(Open XML SDK)과 재개방 모델 비교로 대체했다.
