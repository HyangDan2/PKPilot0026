# WO-0001B 엔지니어링 리포트 — XLSX Engine & Static Workbench

| 항목 | 값 |
| --- | --- |
| 대상 저장소 | `HyangDan2/PKPilot0026` (Public) |
| 제품 | HD2Lab Office Standalone R1.0 |
| Gate | **B1** (B101–B110) |
| 작성 | Pickle B |
| 작성 시각 | 2026-12-11 (KST) |
| 기준 브랜치 | `beta` `2bd5d91` (WO-0000A A0 + WO-0001A A1 머지 후) |
| 작업 브랜치 | `feat/wo-0001-b` → PR → `beta` 스쿼시 머지 → Pages 재배포 |

---

## 1. 목표와 결과 요약

WO-0000B에서 "Node 전용 ExcelJS 드라이버 + 골격 워크벤치"로 끝났던 XLSX 경로를
**브라우저에서 실제로 동작하는 엔진**으로 바꾸고, 이어서 Pickle A의 WO-0000A 산출물
(계약 v0.2.0, OPC, PPTX/DOCX 엔진) 위에 워크벤치를 배선했다.

| WP | 요구 | 상태 | 근거 |
| --- | --- | --- | --- |
| B101 | 브라우저에서 `.xlsx` 바이너리 생성 | **PASS** | `src/browser/writer.ts` — 12파트 OPC, **Open XML SDK 스키마 valid**, ExcelJS·openpyxl이 같은 모델로 읽음 |
| B102 | 실제 `.xlsx` 열기 · 원본 보호 | **PASS** | `reader.ts`·`engine.ts`·`session.ts`, 실패 경로가 원본·현재 문서를 바꾸지 않음(단위·E2E) |
| B103 | Workbook/Sheet/Cell 목록·읽기/쓰기 | **PASS** | `edit.ts`(불변)·`listCells`·`listFormulas`, 왕복 차이 0건 |
| B104 | 수식·서식 보존, 재개방 | **PASS** | 수식·캐시·numFmt·글꼴/채움·병합·틀 고정·열 너비·탭 색 + `exportWorkbook` 자기 검증 |
| B105 | 정적 워크벤치 연동 | **PASS** | 새 워크북/열기(파일·드롭)/셀 편집/저장, 명령 실행·이력 패널 |
| B106 | 형식 탐지(확장자 + ZIP/OPC 검증) | **PASS** | `detect.ts` — 시그니처·ContentTypes·주 파트·확장자 불일치 4단 판정 |
| B107 | Command Execution Test Panel | **PASS** | `command.ts` + `CommandPanel.tsx`, 명령 10종, `CommandResult` 이력 |
| B108 | PPTX 엔진 통합 | **PASS** | A의 `@pkpilot0026/pptx`·`docx`를 지연 로딩으로 배선 — 열기/인벤토리/런 텍스트 편집/저장, E2E 6건(계약 v0.2.1 위) |
| B109 | Fixture · 단위 · E2E | **PASS** | `fixtures/xlsx/browser-workbook.*`, Vitest 210(B 87 · A 123), Playwright 18 |
| B110 | Pages 배포 확인 | **PASS** | `beta` `98499b0` 배포(실행 48805456611), 라이브 **HTTP 200** + 스크린샷 4종(통합 리포트 6절) |

## 2. 아키텍처

```
packages/xlsx/src/
  browser/            브라우저 실행 XLSX 엔진 (순수 TS, DOM/fs 비의존)
    zip.ts            fflate ZIP 래퍼 — 시그니처 판정, 엔트리 순서 보존
    xml.ts            fast-xml-parser 트리 헬퍼 + OOXML 문자열 이스케이프
    detect.ts         형식 탐지 + XlsxFormatError(4개 코드)
    styles.ts         xl/styles.xml ↔ CellStyle, StyleWriter(중복 제거)
    reader.ts         SpreadsheetML → Workbook (공유 문자열·공유 수식·병합·dimension)
    writer.ts         Workbook → OPC 12파트 (CT_Font 스키마 순서 준수)
    formula.ts        수식 부분집합 파서/평가기, 시트 컨텍스트(순환 감지)
    edit.ts           불변 편집(셀/서식/시트)
    engine.ts         open/export 파사드 + 자기 검증 + 역량 선언
    command.ts        명령 실행 계층(CommandResult) — DOM 비의존
  session.ts          계약 v0.2.0 세션: XlsxDocument(DocumentSession + XlsxEngineSurface)
  schemas.ts          함수 입출력 JSON Schema (xlsx.cell.set / sheet.read / sheet.list)
apps/workbench/src/
  App.tsx             문서 상태·명령 실행·파일 입출력 오케스트레이션
  lib/office.ts       PPTX/DOCX 어댑터 + 생성 엔트리 지연 로딩
  lib/document-id.ts  documentId 호출자 발급·영속(localStorage)
  components/         Toolbar · Explorer · Preview(수식줄·그리드·드롭) · Inspector
                      · CommandPanel · OfficeDocumentView · StatusBar
```

## 3. 브라우저 XLSX 엔진

### 3.1 OPC 패키지(12파트)

`[Content_Types].xml`(첫 엔트리) · `_rels/.rels` · `docProps/{core,app}.xml` ·
`xl/workbook.xml` · `xl/_rels/workbook.xml.rels` · `xl/styles.xml` · `xl/sharedStrings.xml` ·
`xl/worksheets/sheetN.xml`

- ZIP은 `fflate`(deflate), 엔트리 순서 유지, `mtime`을 문서 생성 시각으로 고정(결정론적 출력).
- 공유 문자열 중복 제거(`count`/`uniqueCount` 분리), 스타일은 폰트/채움/numFmt/xf 4단 중복 제거.
- `calcPr fullCalcOnLoad="1"` — Excel/LibreOffice가 열 때 재계산하도록 유도.

### 3.2 읽기 규약

| 항목 | 규약 |
| --- | --- |
| 열 폭 | `<dimension>` 마지막 열까지 `null` 셀로 채운다(ExcelJS와 동일) |
| 병합 | 슬레이브 셀은 `{ value: null }` — 앵커만 값 보유 |
| 공유 수식 | 마스터 기준 상대 참조만 이동, `$` 고정 유지 |
| 문자열 | `t="s"`·`t="inlineStr"`·`t="str"`·rich text 런 연결 |
| 날짜 | 시리얼 숫자 유지 + `numFmt` 보존 |
| 메모 | 읽지 않음(저장 시 경고) |

### 3.3 수식 계산(부분집합)

`+ - * / ^ % &`, 비교(`= <> < > <= >=`), `SUM AVERAGE COUNT COUNTA MIN MAX PRODUCT ABS ROUND`,
`A1`/`$B$2`/`A1:B3` 참조, 괄호. 순환 참조는 `circular`, 미지원 함수는 `unsupported`로 구분하고,
저장 시에는 계산 가능한 수식의 캐시 결과를 다시 채운다.

### 3.4 안전

1. 모델 불변 — 편집은 새 워크북을 만들고, 실패한 경로는 새 객체만 버린다.
2. 저장은 `쓰기 → assertXlsx → 재개방 → diffWorkbooks(캐시 포함)` 통과가 성공 조건.
3. 열기 실패는 `WorkbookOpenError(code)`로 끝나고 현재 문서를 바꾸지 않는다.
4. 네트워크 API 없음(`tests/core/offline.test.ts` + E2E 요청 수집).

## 4. 계약 v0.2.x 정렬 (HANDOFF_TO_B 요청 1·4)

A0에서 `0.2.0` 계약에 맞춰 세션을 만들었고, A1에서 `0.2.1`(추가만: `ObjectKind 'table'`,
`DocumentValidation.stats` 선택 필드, `CONTRACT_VERSION` 문자열)이 올라와도 시그니처 변경이 없어
그대로 동작한다(`xlsxEngine.contractVersion`은 `CONTRACT_VERSION`을 그대로 노출).

| 요청 | 반영 |
| --- | --- |
| `PartStore` 공용화 | `XlsxDocument`가 A의 **`PackagePartStore`를 그대로** 쓴다(중복 구현 없음). `context().parts`가 그 객체다 |
| `XlsxEngineSurface` | `readUsedRange`·`setCellValue`·`preservedParts` 구현. 반환은 전부 `ExecutionResult` |
| `partName` 표기 통일 | `writeXlsxParts().partNames`, 명령 결과 `partNames`, 감사 항목 `partName` |
| `documentId` 호출자 발급·영속 | `XlsxDocument.open(bytes, { documentId })`. 워크벤치는 `lib/document-id.ts`가 `파일명+contentHash → id`를 localStorage에 영속해 재개방에서도 같은 id를 쓴다 |
| `CancellationSignal` | `ctx.signal.aborted`면 쓰기 전에 `recoverable: true` 실패(문서 무변경). 단위 테스트 포함 |
| `ExecutionResult`·리비전 | `meta.changedParts`는 **파트 매니페스트 diff**에서만 나온다. `revisionAfter`는 내보낸 바이트의 `sha256:<12hex>:<len>`과 일치(CC-05 테스트) |

### 4.1 바이트 보존 범위

`setCellValue`는 **바뀐 시트 파트 + (필요 시) styles/sharedStrings/workbook**만 다시 쓴다.
테마·차트·이미지·customXml·docProps는 원본 바이트 그대로다(테마 파트 동일성을 테스트로 확인).
시트 파트는 모델 수준 편집이므로 그 파트 안의 미지원 기능(조건부 서식·데이터 유효성)은
사라질 수 있고, `meta.unsupported`로 보고한다 — `preservation: 'part-preserving'`.

## 5. PPTX·DOCX 배선 (B108)

- `apps/workbench/vite.config.ts`·`tsconfig.json`: `@pkpilot0026/{pptx,docx}`와 `/create` 서브패스,
  `opc`·`core`·`contracts`, `xlsx/session` alias 추가(A 소유 파일은 건드리지 않았다).
- **지연 로딩**: 엔진 본체는 `import('@pkpilot0026/pptx')`, 생성은 `import('@pkpilot0026/pptx/create')`.
  번들 청크: `create-*.js` 216 kB(gzip 64) / 369 kB(gzip 124)는 초기 번들에서 분리됨.
- 화면(`OfficeDocumentView`): 슬라이드/구역 목록 + **선택 슬라이드의 도형·표 하위 트리**(A1 `PptxShapeView` 인벤토리) ·
  런 표(텍스트 입력, Enter 적용) · 정체성/패키지 검증/객체 종류/미지원 기능 카드.
- 문서를 열면 워크벤치 작업 영역 자체가 PPTX/DOCX 화면으로 전환된다(툴바 저장 라벨도 포맷에 맞춤).
- 편집은 A 엔진의 `setText`(외과적 치환)만 쓴다. 변경 없는 저장은 **입력 바이트를 그대로** 돌려주며,
  E2E가 파일 해시 동일성을 확인한다.
- 생성: `새 PPTX`·`새 DOCX` 버튼. 생성 산출물은 즉시 같은 세션으로 열려 이어서 편집·저장할 수 있다.
- 한계: A 엔진은 렌더러가 아니므로 워크벤치 화면은 "인벤토리 + 런 편집"이다. `pptx-preview`/`docx-preview`
  슬라이드 렌더는 Gate B2 후보로 남긴다.

## 6. 스키마 오라클 (HANDOFF_TO_B 요청 3)

`npm run qa:ooxml`(= `scripts/ooxml-oracle.ts`)이 Open XML SDK 3.5.1(`ooxml-validate 0.0.5`, MIT)로
실제 산출물을 재검증한다.

| 통제 | 대상 | 기대 | 결과 |
| --- | --- | --- | --- |
| 긍정 1 | `fixtures/xlsx/browser-workbook.xlsx` | valid | **valid** |
| 긍정 2 | 브라우저 엔진 생성(데모 4시트) | valid | **valid** |
| 긍정 3 | 세션 편집 후 내보내기 | valid | **valid** |
| 부정 | `[Content_Types].xml` 제거본 | invalid | **invalid**(필수 파트 누락 검출) |

- 오라클이 **실제 결함을 잡았다**: 처음 산출물은 `xl/styles.xml`의 `<font>` 자식 순서가
  `b → color → sz → name → family`여서 `Sch_UnexpectedElementContentExpectingComplex`가 났다.
  `CT_Font` 순서(`b·i·u → sz → color → name → family`)로 고쳐 전부 valid가 됐다.
- 같은 오라클로 A의 기준 픽스처도 확인했다(참고): `fixtures/pptx/base-deck.pptx`는 python-pptx가 만든
  차트 `c:axId val`이 음수(UInt32 위반)라 6건 실패, `fixtures/xlsx/demo-workbook.xlsx`는 ExcelJS의
  폰트 순서로 1건 실패. **B 산출물만 clean**하다는 뜻이므로, 야간 잡은 B 산출물 + 부정 통제를 대상으로 한다.
- CI: `ci.yml`에 `ooxml` 잡(Node 24, quality 이후) 추가, `ooxml-nightly.yml`로 KST 03:10 야간 실행.
  (워크플로 파일은 GitHub App 권한에 `workflows`가 없어 **웹 세션 커밋**으로 올렸다 — 12절)

## 7. 의존성·락파일 (요청 4)

| 패키지 | 버전 | 라이선스 | 도입 | 비고 |
| --- | --- | --- | --- | --- |
| `fflate` | 0.8.4 | MIT | A(`opc`) + B(`xlsx`) | 같은 버전 하나로 hoist, 중복 설치 없음 |
| `fast-xml-parser` | 5.12.1 | MIT | A(`opc`) + B(`xlsx`) | 동일 |
| `pptxgenjs` | 4.0.1 | MIT | A(`pptx/create`) | 지연 청크에서만 로드 |
| `docx` | 9.16.2 | MIT | A(`docx/create`) | 지연 청크에서만 로드 |

`beta`(`950abd6`)로 리베이스한 뒤 `npm install`로 락파일을 재생성했고, 이어 `npm ci`로
클린 설치를 확인했다. B는 새 OSS를 추가하지 않았다(둘 다 A가 이미 도입한 버전 재사용).

## 8. 워크벤치 UI

- 툴바: 새 워크북 · 새 PPTX · 새 DOCX · 열기(파일) · 저장 · CSV · 명령 패널 · 확대 80/100/120
- XLSX: 수식 입력줄(Enter 반영·Esc 취소·더블클릭 편집), 병합 `colspan/rowSpan`, 열 너비 반영,
  수식 결과 실시간 계산, 검사기(엔진·내보내기 검증·Gate B1), 명령 패널(이력·JSON)
- PPTX/DOCX: 슬라이드/구역 목록, 런 편집 표, 정체성(documentId·리비전)/패키지 검증/미지원 기능 카드
- 드래그&드롭: 미리보기 패널에 `.xlsx/.pptx/.docx`를 떨어뜨리면 연다
- 모바일(≤860px): 패널 세그먼트 전환, office 화면 단일 열, 390px 가로 넘침 0

## 9. 실측 (로컬, Node 24.11.0 / Linux x64)

| 시나리오 | 값 |
| --- | --- |
| 데모 4시트(131셀·수식 15·병합 1) 쓰기 | 7,635 bytes(gzip 6,814) · **12.3 ms** |
| 데모 읽기 | **15.2 ms** |
| 브라우저 픽스처(2시트·36셀·수식 4) | 5,281 bytes · 왕복 차이 0 · **SDK valid** |
| 2,001행 × 6열 쓰기 | 84,645 bytes(gzip 68,341) · **40.1 ms** |
| 2,001행 × 6열 읽기 | **187.9 ms** |
| 세션 편집(데모 파일) | 시트 파트 1개만 변경, 테마 파트 바이트 동일 |
| PPTX 열기(base-deck 58파트) | 5슬라이드 · 객체 51(slide 5·shape 15·run 30·table 1) · 구조 검증 ok |
| PPTX 변경 없는 저장 | 입력 바이트와 SHA-256 동일(E2E) |
| 워크벤치 번들 | 초기 JS 396.8 kB(gzip 128.2), CSS 20.4 kB(gzip 4.6), PPTX create 216 kB·DOCX create 369 kB(지연) |
| 오라클 | 긍정 3건 valid · 부정 1건 invalid (약 3초) |

## 10. 한계와 다음 Gate

1. **XLSX 시트 파트의 미지원 기능** — 조건부 서식·데이터 유효성은 편집한 시트 파트에서 사라질 수 있다(보고됨).
   차트·이미지·테마·customXml은 파트 단위로 보존된다.
2. **수식 전체 재계산** — 10개 함수 부분집합(배열 수식·교차 시트·휘발성 함수 없음).
3. **날짜 타입** — 시리얼 숫자 + 표시 형식 보존.
4. **셀 메모 저장** — 읽기만.
5. **PPTX/DOCX 렌더 프리뷰** — 인벤토리·런 편집만. `pptx-preview`/`docx-preview`는 Gate B2 후보.
6. **대용량** — 2,001행까지 측정. 10만 행·가상화는 Gate B2.
7. **Excel/LibreOffice 실물 대조** — 컨테이너에 오피스 앱이 없어 **NOT TESTED**. 대신 Open XML SDK
   스키마 오라클(긍정·부정 통제)과 ExcelJS·openpyxl 독립 구현으로 대체 검증했다.

## 11. 산출물

| 경로 | 내용 |
| --- | --- |
| `packages/xlsx/src/browser/*` | 브라우저 엔진 11모듈 |
| `packages/xlsx/src/session.ts` · `schemas.ts` | 계약 v0.2.0 세션·JSON Schema |
| `packages/xlsx/test/*` | 단위 테스트 87건(B 몫) — 저장소 전체 210건 |
| `packages/xlsx/poc/generate-browser-fixtures.ts` | 픽스처 생성(`npm run poc:xlsx:browser`) |
| `fixtures/xlsx/browser-workbook.{xlsx,json}` | E2E·단위 테스트 기준 파일(SDK valid) |
| `apps/workbench/src/**` | XLSX 실동작 UI + PPTX/DOCX 화면 |
| `scripts/ooxml-oracle.ts` | 스키마 오라클(`npm run qa:ooxml`) |
| `tests/core/offline.test.ts` · `tests/e2e/*` | 외부 전송 0건 · E2E 18건 |
| `apps/workbench/src/components/OfficeDocumentView.tsx` | PPTX/DOCX 화면(슬라이드·런·객체 인벤토리·검증) |
| `.github/workflows/{ci,ooxml-nightly}.yml` | 오라클 잡 + 야간 실행 |
| `docs/engineering-b/wo-0001/*` | 본 문서 4종 |
