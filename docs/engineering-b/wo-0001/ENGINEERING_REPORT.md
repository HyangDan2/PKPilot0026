# WO-0001B 엔지니어링 리포트 — XLSX Engine & Static Workbench

| 항목 | 값 |
| --- | --- |
| 대상 저장소 | `HyangDan2/PKPilot0026` (Public) |
| 제품 | HD2Lab Office Standalone R1.0 |
| Gate | **B1** (B101–B110) |
| 작성 | Pickle B |
| 작성 시각 | 2026-12-11 (KST) |
| 기준 브랜치 | `beta` `136361f` |
| 작업 브랜치 | `feat/wo-0001-b` → PR → `beta` 스쿼시 머지 → Pages 재배포 |

---

## 1. 목표와 결과 요약

WO-0000B에서 "Node 전용 ExcelJS 드라이버 + 골격 워크벤치"로 끝났던 XLSX 경로를
**브라우저에서 실제로 동작하는 엔진**으로 바꾸고, 워크벤치에서 파일을 만들고·열고·고치고·저장하는
전 과정을 실동작으로 연결했다.

| WP | 요구 | 상태 | 근거 |
| --- | --- | --- | --- |
| B101 | 브라우저에서 `.xlsx` 바이너리 생성 | **PASS** | `src/browser/writer.ts`, 12파트 OPC, ExcelJS·openpyxl이 읽음 |
| B102 | 실제 `.xlsx` 열기 · 원본 보호 | **PASS** | `reader.ts`·`engine.ts`, 실패 경로가 원본을 건드리지 않음(단위·E2E) |
| B103 | Workbook/Sheet/Cell 목록·읽기/쓰기 | **PASS** | `edit.ts`(불변 편집)·`listCells`·`listFormulas`, 왕복 차이 0 |
| B104 | 수식·서식 보존, 재개방 | **PASS** | 수식·캐시·numFmt·글꼴/채움·병합·틀 고정·열 너비·탭 색, `exportWorkbook` 자기 검증 |
| B105 | 정적 워크벤치 연동 | **PASS** | 새 워크북/열기(파일·드래그)/셀 편집/저장, 명령 실행·이력 패널 |
| B106 | 형식 탐지(확장자 + ZIP/OPC 검증) | **PASS** | `detect.ts` — 확장자·시그니처·ContentTypes·주 파트·불일치 4단 판정 |
| B107 | Command Execution Test Panel | **PASS** | `command.ts` + `CommandPanel.tsx`, 10개 명령, `CommandResult` 이력 |
| B108 | PPTX 엔진 통합 | **BLOCKED** | `packages/pptx`는 여전히 placeholder(14줄 상수) — 13.1 정책에 따라 차단 기록 |
| B109 | Fixture · 단위 · E2E | **PASS** | `fixtures/xlsx/browser-workbook.*`, Vitest 69, Playwright 12 |
| B110 | Pages 배포 확인 | **PASS** | `beta` 머지 후 배포, HTTP 200 + 스크린샷(통합 리포트 4절) |

## 2. 아키텍처

```
packages/xlsx/src/
  browser/
    zip.ts      fflate(ZIP) 래퍼 — 시그니처 판정, 엔트리 읽기/쓰기(순서 보존)
    xml.ts      fast-xml-parser 트리 헬퍼 + OOXML 문자열 이스케이프
    detect.ts   형식 탐지(확장자 × ZIP/OPC 구조) + XlsxFormatError
    styles.ts   xl/styles.xml ↔ CellStyle, StyleWriter(폰트/채움/numFmt/xf 중복 제거)
    reader.ts   SpreadsheetML → Workbook (공유 문자열, 공유 수식 이동, 병합 정규화)
    writer.ts   Workbook → OPC 12파트(ContentTypes·rels·docProps·workbook·styles·sst·sheets)
    formula.ts  수식 부분집합 파서/평가기, 시트 컨텍스트(순환 감지), 캐시 재계산
    edit.ts     불변 편집(셀/서식/시트) — 원본 보호의 토대
    engine.ts   open/export 파사드, 자기 검증, 역량 선언, 코덱 등록
    command.ts  명령 실행 계층(공용 실행 결과 구조) — UI 비의존
    index.ts    공개 표면
  exceljs/      (기존) Node 전용 교차 검증 드라이버
apps/workbench/src/
  App.tsx       문서 상태·명령 실행·파일 입출력 오케스트레이션
  components/   Toolbar(새/열기/저장/명령) · Explorer · Preview(수식 입력줄·그리드·드롭)
                · Inspector(엔진·내보내기 검증) · CommandPanel(실행·이력·JSON) · StatusBar
  lib/format.ts 수식 계산 결과 표시 포매터(셀 1개 컨텍스트 공유)
```

모델 경계는 WO-0000B 그대로다: `packages/*`는 DOM·Node API 비의존, 입출력은 `Uint8Array`.
브라우저 엔진은 `src/browser`에만 있고 ExcelJS 드라이버는 `src/exceljs`에 남아 교차 검증에 쓰인다.

## 3. OPC/SpreadsheetML 구현

### 3.1 쓰기 파트(12개)

`[Content_Types].xml`(첫 엔트리) · `_rels/.rels` · `docProps/core.xml` · `docProps/app.xml` ·
`xl/workbook.xml` · `xl/_rels/workbook.xml.rels` · `xl/styles.xml` · `xl/sharedStrings.xml` ·
`xl/worksheets/sheetN.xml`

- ZIP은 `fflate`(stored/deflate), 엔트리 순서를 그대로 유지하고 `mtime`을 문서 생성 시각으로 고정한다
  (같은 모델 → 같은 바이트, 테스트 재현성).
- 공유 문자열은 값 기준 중복 제거(`count`/`uniqueCount` 분리).
- 스타일 표는 폰트/채움/numFmt/xf 4단 중복 제거. 폰트 0번·채움 0/1(none, gray125)은 OOXML 관례 고정.
- `calcPr fullCalcOnLoad="1"` — Excel/LibreOffice가 열 때 재계산하도록 유도(캐시 값 불일치 방지).

### 3.2 읽기 규약

| 항목 | 규약 | 이유 |
| --- | --- | --- |
| 열 폭 | `<dimension>`의 마지막 열까지 행을 `null` 셀로 채운다 | 빈 셀로 끝나는 행의 폭을 잃지 않음(ExcelJS와 동일) |
| 병합 | 슬레이브 셀은 `{ value: null }`로 비운다 | 앵커만 값 보유 — 왕복 비교 성립 |
| 공유 수식 | 마스터의 상대 참조만 (행/열) 오프셋 이동, `$` 고정 유지 | Excel이 채운 열에서도 셀별 수식 복원 |
| 문자열 | `t="s"`(공유)·`t="inlineStr"`·`t="str"`·rich text 런 연결 | ExcelJS·Excel 산출물 모두 수용 |
| 날짜 | 시리얼 숫자 유지, 표시 형식만 보존 | R1.0 모델에 날짜 타입이 없음(상위 계층 변환) |
| 메모 | 읽지 않음 | Gate B1 범위 밖, 저장 시 경고 |

## 4. 수식 계산(부분집합)

`formula.ts`는 토크나이저 + 재귀 하강 파서로 다음을 지원한다.

- 연산자: `+ - * / ^ % &`, 비교 `= <> < > <= >=`, 단항 부호, 괄호
- 함수: `SUM AVERAGE COUNT COUNTA MIN MAX PRODUCT ABS ROUND`
- 참조: `A1`, `$B$2`, 범위 `A1:B3`(함수 인자)
- 셀 값 조회는 시트 컨텍스트가 재귀 계산하고 `visiting` 집합으로 순환을 감지한다.

계산 불가(미지원 함수·0 나눗셈·순환·문법)는 `{ ok: false, error }`로 돌려주고, 저장 시에는
기존 캐시 값을 유지한다. 워크벤치는 화면 표시와 저장 직전 캐시 채우기에 같은 평가기를 쓴다.

## 5. 안전 설계 (B102)

1. **불변 모델**: 편집 함수는 새 `Workbook`을 돌려준다. 실패한 경로는 새 객체만 버린다.
2. **자기 검증 저장**: `exportWorkbook`은 `쓰기 → assertXlsx → 다시 읽기 → diffWorkbooks(수식 캐시 포함)`
   순서로 확인하고, 어느 단계든 실패하면 `WorkbookExportError(stage)`를 던진다.
   워크벤치는 아티팩트가 없으면 다운로드를 만들지 않는다(부분 파일 없음).
3. **열기 실패 격리**: `openWorkbook`은 `WorkbookOpenError(code)`만 던지고 현재 문서 상태를 바꾸지 않는다.
4. **외부 전송 0건**: 엔진·워크벤치 소스에 `fetch`/XHR/WebSocket/EventSource/sendBeacon이 없고
   (`tests/core/offline.test.ts`), E2E가 브라우저 요청을 수집해 모두 같은 오리진 GET임을 확인한다.

## 6. 형식 탐지 (B106)

`probeFormat(bytes, 파일명?)`은 순서대로 판정한다.

1. ZIP 시그니처(`PK\x03\x04`) — 없으면 `unknown`(텍스트 파일은 "CSV/TSV는 XLSX가 아님" 사유)
2. ZIP 해석 실패(잘림·손상) — `zip` + 사유
3. `[Content_Types].xml` 존재 — 없으면 `zip`
4. `Override`의 주 파트 ContentType → `xlsx`/`pptx`/`docx`/`zip`
5. 확장자 일치 여부(`extensionMatches`) — `.docx` 내용을 `.xlsx`로 열면 `extension-mismatch`

`assertXlsx`가 위 결과를 코드(`not-zip`/`not-opc`/`not-xlsx`/`extension-mismatch`)로 바꿔 던진다.

## 7. 명령 실행 계층 (B105·B107)

```ts
interface CommandResult {
  id: string; command: string; label: string;
  status: 'ok' | 'error';
  startedAt: string; finishedAt: string; durationMs: number;
  summary: string;
  data: Record<string, unknown>;
  warnings: string[];
  error?: { code: string; message: string };
}
```

- 명령 10종: `describe-engine` `list-sheets` `read-cell` `write-cell` `add-sheet` `list-cells`
  `evaluate-formula` `probe-package` `export-xlsx` `bench-write-read`
- 실행 결과는 항상 위 구조로 정규화되고(예외도 `status: 'error'`), 워크벤치는 이력을 최대 30건 보관하며
  선택한 결과의 JSON을 그대로 보여준다.
- 부수 효과(다운로드)는 `artifacts`로 분리해 UI가 처리한다 — 엔진/명령 계층은 DOM을 모른다.
- 이 구조는 Pickle A가 `packages/contracts`에 공용 실행 결과 타입을 올리면 그 타입으로 교체한다
  (`HANDOFF_TO_A.md` 3절).

## 8. 의존성 결정

| 후보 | 결정 | 근거 |
| --- | --- | --- |
| ExcelJS 4.4.0 in browser | **미채택** | Buffer 폴리필·번들 크기(수백 KB+) 부담. Node 교차 검증용으로 유지 |
| fflate 0.8.4 (MIT) | **채택** | ZIP 읽기/쓰기, 브라우저·Node 동일 코드, 의존성 0 |
| fast-xml-parser 5.12.1 (MIT) | **채택** | OOXML 파트 파싱. `parseTagValue:false`로 값 해석을 직접 제어 |
| 자체 XML 파서 | 미채택 | Excel·ExcelJS 산출물의 네임스페이스·속성 편차를 라이브러리로 흡수 |

워크벤치 번들: **JS 378.9 kB (gzip 122.5 kB)**, CSS 18.8 kB (gzip 4.35 kB).
WO-0000B(JS 239 kB / gzip 75 kB) 대비 +140 kB — 엔진 2종 의존성과 명령 계층을 포함한 값이다.

## 9. 실측 (로컬, Node 24.11.0 / Linux x64)

| 시나리오 | 값 |
| --- | --- |
| 데모 4시트(131셀·수식 15·병합 1) 쓰기 | 7,635 bytes (gzip 6,814) · **12.3 ms** |
| 데모 읽기 | **15.2 ms** |
| 파트/공유 문자열/xf | 12 · 61 · 11 |
| 브라우저 픽스처(2시트·36셀·수식 4) | 5,281 bytes, 왕복 차이 0 |
| 2,001행 × 6열 쓰기 | 84,645 bytes (gzip 68,341) · **40.1 ms** |
| 2,001행 × 6열 읽기 | **187.9 ms** |
| 2,001행 왕복(테스트) | 249–342 ms (예산 20초) |
| ExcelJS 산출물 → 브라우저 리더 | 차이 0건 |
| 브라우저 산출물 → ExcelJS 리더 | 차이 0건 |
| 브라우저 산출물 → openpyxl 3.1.5 | 값·수식·캐시·서식·병합·틀 고정 일치 |

## 10. 워크벤치 UI

- 툴바: 새 워크북 · 열기(숨은 파일 입력) · 저장 `.xlsx` · CSV 내보내기 · 명령 패널 · 확대 80/100/120
- 수식 입력줄: 선택 셀 주소 + 값/수식 입력(Enter 반영, Esc 취소, 더블클릭으로 편집 시작)
- 그리드: 병합 `colspan/rowspan` 렌더, 파일의 열 너비 반영, 수식 결과 실시간 계산, ƒ 배지
- 드래그&드롭: 미리보기 패널에 `.xlsx`를 떨어뜨리면 열림(오버레이 표시)
- 검사기: 셀 값/수식/서식, 시트 구조, 문서 요약, **엔진**, **내보내기 검증**(바이트·파트·차이·소요), Gate B1 표
- 상태바: 파일명·저장 여부·시트 위치·셀·결과 알림(6초/오류 12초)
- 모바일(≤860px): 패널 세그먼트 전환, 명령 패널 단일 열, 390px에서 가로 넘침 0

## 11. 한계와 다음 Gate

1. **차트·조건부 서식·이미지·데이터 유효성** — 모델에 없음(Gate B2).
2. **셀 메모 저장** — 읽기만, 저장 시 경고.
3. **날짜 타입** — 시리얼 숫자로만 다룬다(표시 형식 보존).
4. **대용량** — 2,001행 확인. 10만 행·가상화는 Gate B2(B007 Grid 후보 확정 후).
5. **되돌리기** — 미구현(모델 불변이라 스냅샷 스택으로 붙일 수 있음).
6. **Excel/LibreOffice 실물 대조** — 컨테이너에 오피스 앱이 없어 **NOT TESTED**.
   대신 ExcelJS·openpyxl 두 독립 구현으로 양방향 확인했다.

## 12. B108 — PPTX 엔진 통합 차단 기록

13.1 정책에 따라 `beta` `136361f` 시점의 Pickle A 산출물을 확인했다.

| 경로 | 상태 |
| --- | --- |
| `packages/pptx/src/index.ts` | `PPTX_SCAFFOLD_VERSION`·`PPTX_PRESENTATION_PART` 상수만 (placeholder) |
| `packages/contracts/src/index.ts` | `DocumentFormat`·`FORMAT_DESCRIPTORS`·스캐폴드 버전뿐 — 실행 결과·`PartStore` 계약 없음 |
| `packages/opc` · `packages/core` | 스캐폴드 상수만 |
| `fixtures/pptx` | README 예약만 |

따라서 **B108 = BLOCKED (awaiting Pickle A PPTX Engine)**. 허위 PASS/Stub을 만들지 않았고,
워크벤치 검사기에도 `B108 BLOCKED`로 표시한다. 통합에 필요한 계약·접점은 `HANDOFF_TO_A.md`에 정리했다.

## 13. 산출물

| 경로 | 내용 |
| --- | --- |
| `packages/xlsx/src/browser/*` | 브라우저 엔진 11개 모듈 |
| `packages/xlsx/test/browser-codec.test.ts` · `browser-engine.test.ts` | 단위 테스트 41건 |
| `packages/xlsx/poc/generate-browser-fixtures.ts` | 픽스처 생성(`npm run poc:xlsx:browser`) |
| `fixtures/xlsx/browser-workbook.xlsx` · `.json` | E2E·단위 테스트 기준 파일 |
| `apps/workbench/src/**` | 워크벤치 실동작 UI(툴바·수식줄·명령 패널 등) |
| `tests/core/offline.test.ts` | 외부 전송 0건 강제 |
| `tests/e2e/workbench-xlsx.spec.ts` | 실동작 E2E 6건 |
| `docs/engineering-b/wo-0001/*` | 본 문서 4종 |
