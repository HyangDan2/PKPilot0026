# ENGINEERING REPORT — WO-0002B (Object Control & Inspector)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle B (심재혁 님 워크벤치) |
| 작업 브랜치 | `feat/wo-0002-b` |
| 기준 (`beta`) | `6de8789` (WO-0002A Gate A2 스쿼시 머지 후) |
| 계약 | `@pkpilot0026/contracts` **0.3.0** (A 소유, 변경 없음) |
| 범위 | B201~B209 (XLSX 객체 제어 · 공통 탐색기/검사기/명령 패널 · DOCX 통합) |
| 수정 금지 영역 | `packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/mcp` — **diff 0줄** |

---

## 1. 이번 Gate에서 바뀐 것 (요약)

| WP | 결과 | 핵심 산출물 |
| --- | --- | --- |
| B201 범위 읽기/쓰기 | PASS | `packages/xlsx/src/browser/range.ts`, 명령 `read-range`·`write-range`·`clear-range` |
| B202 시트 추가/삭제/복제 | PASS | `packages/xlsx/src/browser/package.ts` — OPC 파트 증분 저장(비대상 시트 바이트 보존) |
| B203 셀 서식·표시 형식 | PASS | `packages/xlsx/src/browser/styles-patch.ts` — 기존 `styles.xml`에 새 xf만 추가 |
| B204 수식·병합 | PASS | `merge-cells`·`unmerge-cells`·`formula-contract`, 수식 캐시 보존 규약 |
| B205 공통 탐색기 | PASS | `apps/workbench/src/lib/tree.ts` — XLSX·PPTX·DOCX 공통 트리 |
| B206 공통 검사기 | PASS | `apps/workbench/src/lib/inspect.ts` + `components/Inspector.tsx` |
| B207 형식 인식 명령 패널 | PASS | `apps/workbench/src/lib/commands.ts` + `components/CommandPanel.tsx` |
| B208 DOCX 엔진 통합 | PASS | `execute()` 어댑터 + `components/ObjectTools.tsx` (PPTX 15 · DOCX 13 함수) |
| B209 Undo/Redo UI | 준비 완료 · 엔진 대기 | 툴바 비활성 버튼·상태 칩. `Transaction` 계약은 있고 구현은 WO-0003A(A306) |

---

## 2. B202 — 패키지(OPC) 수준 시트 편집

### 2.1 문제

WO-0001B의 저장 경로(`exportWorkbook`)는 모델 전체를 다시 써서 `.xlsx`를 만들었다.
시트 하나를 추가해도 모든 시트 파트 바이트가 바뀌고, 손대지 않은 시트의 조건부 서식·테마 참조가
사라질 수 있었다. WO-0002B의 요구는 "실제 시트 파트 생성·삭제·복제 + 비대상 시트 바이트 보존"이다.

### 2.2 설계

`WorkbookPackage` = 원본 ZIP 엔트리(불변) + 모델 시트와 1:1인 `SheetPartRef[]` + 이번 편집이 만든
파트(`created`)·지운 파트(`removed`) + 열 때의 시트 지문(`baseFingerprints`).

```ts
const pkg = withBaseFingerprints(openWorkbookPackage(bytes, name), opened.workbook);
const added = addSheetToPackage(pkg, '신규');          // xl/worksheets/sheetN.xml + rId + sheetId
const report = await exportWorkbookPackage(added.pkg, model);
// report.preservedSheetParts: 원본 그대로 쓴 시트 파트
// report.rewrittenParts: 내용이 바뀌어 다시 쓴 시트 파트
// report.verified: 쓰기 → 형식 검증 → 재개방 → 모델 비교 + 보존 파트 바이트 재확인
```

저장 시 갱신하는 파트:

| 파트 | 갱신 조건 | 방식 |
| --- | --- | --- |
| `xl/worksheets/sheetN.xml` | 내용 지문이 열 때와 다르거나 새 파트 | 모델에서 렌더 (`inlineStr`, 기존 xf 인덱스 재사용) |
| `xl/styles.xml` | 새 서식이 필요할 때만 | 기존 XML 뒤에 numFmt/font/fill/xf 추가 |
| `xl/workbook.xml` | 시트 이름·순서·rId·sheetId 변화 | `<sheets>` 블록만 교체 |
| `xl/_rels/workbook.xml.rels` | 시트 추가/삭제·styles 관계 신설 | worksheet 관계만 다시 만들고 나머지 보존 |
| `[Content_Types].xml` | 새 파트/지운 파트 | Override 추가·삭제 |
| `docProps/app.xml` | 시트 이름 변화 | HeadingPairs·TitlesOfParts만 교체 |
| `xl/calcChain.xml` | 수식 있는 시트를 다시 쓸 때 | **제거**(Excel이 열 때 재생성) + 경고 |

### 2.3 복제의 정직한 한계

복제본은 원본 시트 파트 **바이트를 그대로 복사**한다. 원본 시트에 고유 관계(그림/표/차트)가 있으면
관계 파트도 복사하지만 **대상 파트는 공유**한다. 이 사실을 `warnings`로 보고한다(엔진 A302 한계와 동일).
픽스처(`browser-workbook.xlsx`)의 두 시트는 고유 관계가 없어 완전한 바이트 복제다.

### 2.4 안전장치

- `assertSheetAlignment`: 모델 시트 수·이름이 패키지와 어긋나면 **저장을 거부**한다(시트 유실 방지).
- 보존했다고 보고한 시트 파트는 출력 ZIP에서 바이트 동일인지 다시 확인하고, 다르면 `verified=false` + diff.
- 형식 검증(`probeFormat`)과 재개방(`readXlsxBrowser`)을 모두 통과해야 성공이다.

---

## 3. B203 — 서식 인덱스 보존

기존 `StyleWriter`는 `styles.xml`을 처음부터 다시 만들었다. 손대지 않은 시트가 `s="3"`으로
참조하는 xf가 다른 서식을 가리키게 되는 문제다.

`StylesPatcher`는 기존 XML을 파싱해 (fontId, fillId, numFmtId, alignment) 키로 xf를 재사용하고,
없는 것만 뒤에 덧붙인다.

- 재사용 후보는 `borderId=0`인 xf로 제한한다 — 모델이 테두리를 표현하지 않으므로, 테두리 있는 xf를
  재사용하면 사용자가 요청하지 않은 테두리가 입혀진다.
- 새 항목이 없으면 `changed=false`이고 원본 XML을 **바이트 그대로** 돌려준다.
- 표시 형식은 ECMA-376 내장 id를 우선 재사용하고, 사용자 형식만 새 id(164~)를 만든다.
- `styles.xml`이 없는 패키지는 내부 `StyleWriter`로 새로 만든다.

---

## 4. B204 — 수식·병합 계약

### 4.1 수식 계약 (`formula-contract` 명령·검사기 카드)

| 항목 | 값 |
| --- | --- |
| 계산기 | 부분집합(9개 함수: SUM·AVERAGE·COUNT·COUNTA·MIN·MAX·PRODUCT·ABS·ROUND) |
| 연산자 | `+ - * / ^ % & = <> < > <= >=` |
| 참조 | `A1`, `$B$2`, `A1:B3`(같은 시트) |
| 미지원 | 배열 수식·교차 시트·휘발성 함수·그 외 내장 함수 |
| 미지원 시 동작 | **기존 캐시 값 보존**. 결과를 만들어 내지 않는다(`fabricateResult: false`) |
| 저장 시 | 계산 가능한 수식만 캐시를 갱신하고, `calcPr fullCalcOnLoad="1"`로 Excel 재계산을 유도 |

E2E·단위 테스트로 `=VLOOKUP(...)` 미지원 수식이 결과 없이 저장되고 재개방에서도 수식만 남는 것을 확인했다.

### 4.2 병합

- 병합은 앵커 값만 남기고 슬레이브 셀을 비운다. 리더가 슬레이브를 `{ value: null }`로 돌려주므로
  모델도 같은 규약을 따른다(왕복 diff 0).
- 한 셀 병합·중복 병합·기존 병합과의 겹침은 `RangeInputError`(`single-cell`·`already-merged`·`overlap`).
- 병합 해제는 선택 범위와 **겹치는** 병합을 모두 해제한다(엑셀과 같은 동작).
- 범위 쓰기/서식 적용에서 병합 슬레이브는 건너뛰고 `skipped`로 보고한다.

---

## 5. B205~B207 — 공통 탐색기 · 검사기 · 명령 패널

### 5.1 탐색기 (`lib/tree.ts`)

| 형식 | 계층 |
| --- | --- |
| XLSX | Workbook → Sheet → 사용 범위 / 병합 / 수식 셀 / 보존 파트(차트·그림·표·피벗·메모·매크로) |
| PPTX | Presentation → Slide → Shape / Table / Picture / Chart(graphicFrame) |
| DOCX | Document → 구역(본문·머리글/바닥글) → Paragraph → Run, 표 셀 Run, 그림 |

각 노드는 `InspectTarget`을 들고 있어 클릭 → 검사기 속성이 바로 바뀐다. PPTX 노드에는
`inspect().objects[].ref`(`pkref1:`)를 붙여 참조를 화면에서 확인할 수 있고, 선택 객체의 참조는
검사기에 `참조(pkref1)` 행으로 노출된다.

### 5.2 검사기 (`components/Inspector.tsx`)

한 컴포넌트가 제목·속성 행·태그·**실제 Capability**(`supported/partial/unsupported/preserved`)를
공통 모양으로 보여 준다. XLSX는 셀·시트·범위·병합·파트, PPTX는 슬라이드·도형, DOCX는 구역·문단·런·그림을
같은 카드로 표시한다. 엔진 카드에는 모듈·의존성·오프라인 여부와 기능별 상태가 붙는다.

### 5.3 명령 패널 (`components/CommandPanel.tsx`)

- 현재 형식의 명령만 노출하고(`data-format`), 각 옵션에 `[지원]/[부분]/[미지원]`을 붙인다.
- 미지원 명령은 실행 버튼을 막고 이유(`statusNote`)를 보여 준다(예: XLSX 차트 편집·조건부 서식,
  PPTX 슬라이드 추가(구 UI 명령), DOCX 이미지 삽입).
- XLSX 20개 명령(기존 10 + B201~B204 10), PPTX 7개, DOCX 6개. PPTX/DOCX에는 `execute-function`
  (functionId + JSON)이 있어 A의 28개 계약 함수를 전부 실행할 수 있다.

---

## 6. B208 — DOCX 엔진 통합 (WO-0002A)

`6de8789`에서 A의 WO-0002A가 `beta`로 들어왔다(계약 0.3.0, PPTX 15 + DOCX 13 함수, `pkref1` 참조).
B는 A 소유 파일을 한 줄도 수정하지 않고 다음을 배선했다.

- `apps/workbench/src/lib/office.ts`: 어댑터에 `execute(functionId, request)`·`resolveReference(ref)`·
  `objects()`·`refresh()` 추가. `inventory`는 편집 후 `refresh()`로 다시 읽는다.
- `apps/workbench/src/lib/object-tools.ts`: 선택 객체별 도구 — PPTX 슬라이드 추가/복제/삭제/이동,
  도형 위치·크기(인치→EMU)·텍스트·삭제, 표 셀·행, 노트 읽기/쓰기, 그림 대체텍스트·교체,
  DOCX 문단 목록/삽입/삭제/교체, 섹션 페이지 설정, 머리글/바닥글 조회, 그림 목록/교체.
  대상 지정은 가능하면 `{ ref }`를 쓰고, 없으면 `{slideIndex, shapeId}`·`{index}`를 쓴다.
- `components/ObjectTools.tsx`: 도구 선택·필드·파일(base64) 실행, 결과의 `changedParts`·
  `unsupported`를 그대로 표시.
- 슬라이드 추가/삭제 후 `officeDoc.refresh()` + `officeTick`으로 탐색기·탭을 즉시 갱신한다
  (초기 구현에서 `useMemo([doc])` 캐시 때문에 탭이 갱신되지 않던 결함을 E2E에서 잡아 수정).

E2E로 PPTX 슬라이드 추가·삭제, 도형 위치 변경 후 저장·재개방, DOCX 문단 삽입 후 저장·재개방을 확인했다.

---

## 7. B209 — Undo/Redo 상태

- 계약: `packages/contracts/src/result.ts`의 `Transaction`(`apply`·`commit`·`abort`)이 **정의만** 있고
  A306(WO-0003A) 구현은 아직 없다.
- 워크벤치: 툴바에 `↶ 실행 취소`·`↷ 다시 실행`과 `Undo/Redo · 대기` 칩을 두고 **비활성**으로 표시한다.
  Gate 카드에도 `B209 · Transaction 대기 · BLOCKED`로 기록한다.
- XLSX 모델은 불변이므로 UI 수준 스냅샷 Undo를 만들 수는 있지만, 엔진 계약과 다른 의미가 되어
  **하지 않았다**(허위 완료 금지). WO-0003A에서 `Transaction`이 오면 어댑터에 연결만 하면 된다.

---

## 8. 변경 파일

| 경로 | 내용 |
| --- | --- |
| `packages/xlsx/src/browser/range.ts` (신규) | 범위 파싱·읽기/쓰기/지우기·서식 패치·병합/해제 |
| `packages/xlsx/src/browser/styles-patch.ts` (신규) | styles.xml 증분 패처 |
| `packages/xlsx/src/browser/package.ts` (신규) | OPC 패키지 증분 저장·시트 구조 편집·보존 파트 분류 |
| `packages/xlsx/src/browser/writer.ts` | `renderWorksheet`·`renderSheetsBlock`·`emptyWorksheetXml` 공개 |
| `packages/xlsx/src/browser/command.ts` | 명령 10종 추가, `structure` 서술자, `export-xlsx` 패키지 경로 |
| `packages/xlsx/src/browser/formula.ts` | 재계산 시 셀 메모 보존, 지원 함수 상수 |
| `packages/xlsx/src/browser/styles.ts` | 폰트/채움/표시형식 파서 공개(패처 공용) |
| `apps/workbench/src/App.tsx` | 패키지 상태·범위 선택·구조 변경·검사기·도구 배선 |
| `apps/workbench/src/lib/{commands,inspect,inspector-view,tree,object-tools}.ts` (신규) | 공통 UI 모델 |
| `apps/workbench/src/components/{Explorer,Inspector,CommandPanel,OfficeDocumentView,RangeBar,ObjectTools}.tsx` | 공통 화면 |
| `scripts/ooxml-oracle.ts` | 패키지 증분 산출물 + A 픽스처 4종 긍정 케이스 |
| `tests/e2e/workbench-b2.spec.ts` (신규) | Gate B2 E2E 14건 |
| `packages/xlsx/test/{range,styles-patch,package-preservation,command-b2}.test.ts` (신규) | 단위 테스트 43건 |

---

## 9. 남은 한계 (정직한 기록)

1. 시트 파트 재작성 시 그 시트의 조건부 서식·데이터 유효성은 보존되지 않는다(WO-0001B 한계 유지,
   `meta.unsupported`·검사기 미지원 카드로 표시). 손대지 않은 시트는 바이트 그대로다.
2. 복제 시트가 그림/표/차트 관계를 공유한다(A302 전).
3. 공유 문자열은 다시 쓴 시트에서 `inlineStr`로 쓴다(다른 시트의 sharedStrings 인덱스는 보존).
4. 렌더 프리뷰(pptx-preview/docx-preview)는 Gate B2 범위 밖 — 엔진 왕복과 화면 대조 QA는 미실시.
5. 실제 PowerPoint/Word 재열기는 환경에 Office가 없어 미실시(스키마 오라클로 대체).
