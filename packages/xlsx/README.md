# `@pkpilot0026/xlsx` — XLSX 모델 · 브라우저 엔진 · ExcelJS 드라이버

**소유: Pickle B**

| 계층 | 경로 | 실행 환경 | 역할 |
| --- | --- | --- | --- |
| 모델 | `src/model.ts`, `src/address.ts`, `src/verify.ts`, `src/csv.ts` | 공용(순수 TS) | `Workbook → Sheet → Cell`, A1 주소, 왕복 비교, CSV |
| **브라우저 엔진** | `src/browser/*` | **브라우저**·Node·Tauri WebView | 실제 `.xlsx` 생성/열기, 형식 탐지, 수식 계산(부분집합), 명령 실행 |
| ExcelJS 드라이버 | `src/exceljs/*` | Node 전용 | ExcelJS 4.4.0 기반 교차 검증용 리더/라이터 |

## 브라우저 엔진 API

```ts
import {
  openWorkbook,      // Uint8Array + 파일명 → { workbook, probe, bytes, durationMs }
  exportWorkbook,    // 모델 → 쓰기 → 형식 검증 → 재개방 비교 (실패 시 예외, 원본 불변)
  writeXlsxBrowser,  // 모델 → Uint8Array (동기)
  readXlsxBrowser,   // Uint8Array → 모델
  probeFormat,       // 확장자 + ZIP/OPC 내부 구조 판정
  runCommand,        // 명령 실행 + CommandResult(이력용 공용 구조)
} from '@pkpilot0026/xlsx';
```

### 안전 규약

1. 모델은 불변이다 — 편집(`setCellValue`·`setCellInput`·`setCellStyle`)은 항상 새 워크북을 만든다.
2. 저장은 `쓰기 → 형식 재검증 → 다시 읽기 → 원본 모델과 비교`를 통과해야 성공이다.
   실패는 `WorkbookExportError(stage: 'write'|'validate'|'reread')`로 던지고 부분 파일을 만들지 않는다.
3. 열기 실패는 `WorkbookOpenError(code)`로 끝나고 현재 문서를 건드리지 않는다.
4. 네트워크 호출이 없다 — `fetch`·XHR·WebSocket·sendBeacon 미사용(`tests/core/offline.test.ts`).

### 지원 범위 (Gate B1)

| 요소 | 지원 | 비고 |
| --- | --- | --- |
| 셀 값(문자·숫자·불리언·빈 셀) | ✅ | 공유 문자열 + 인라인 문자열 읽기 |
| 수식 텍스트 + 캐시 결과 | ✅ | `<f>`/`<v>`, 공유 수식(마스터 기준 상대 참조 이동) |
| 수식 계산(부분집합) | ✅ | 사칙연산·`^`·`%`·`&`·비교, `SUM AVERAGE COUNT COUNTA MIN MAX PRODUCT ABS ROUND` |
| 표시 형식(numFmt) | ✅ | 내장 id 표 + 사용자 id(164~) |
| 글꼴(bold/italic/underline/color) · 채움색 · 가로 정렬 | ✅ | 색은 `#RRGGBB`로 정규화(ARGB 알파 제거) |
| 병합 · 틀 고정 · 열 너비/숨김 · 탭 색 | ✅ | 병합 슬레이브 셀은 비운다(앵커만 값) |
| 날짜 | 숫자 시리얼 그대로 | 표시 형식은 보존, 값 변환은 상위 계층 몫 |
| 셀 메모/코멘트 | 읽기만(무시) | 저장하지 않고 경고로 알린다 |
| 차트 · 조건부 서식 · 이미지 · 데이터 유효성 | ❌ | Gate B2 이후 |

## 계약 v0.2.0 세션 — `@pkpilot0026/xlsx/session`

```ts
import { XlsxDocument, xlsxEngine } from '@pkpilot0026/xlsx/session';

const doc = XlsxDocument.open(bytes, { documentId: 'doc:caller-issued' });
doc.inspect();                                                    // DocumentInventory
await doc.readUsedRange(doc.context(), '매출 요약');                // ExecutionResult<RangeView>
await doc.setCellValue(doc.context(), { sheet: 'S', address: 'B2' }, { kind: 'number', value: 1 });
await doc.export();                                               // 변경 없으면 입력 바이트 그대로
```

- Pickle A의 `PackagePartStore`·`identityFor`·`revisionOf`·`validateSchema`를 그대로 쓴다(중복 구현 없음).
- 편집은 **바뀐 시트 파트(+필요 시 styles/sharedStrings)** 만 쓴다 — 테마·차트·이미지·customXml은 바이트 동일.
- `meta.changedParts`는 파트 매니페스트 diff가 유일한 원천, `revisionAfter`는 내보낸 바이트의 SHA-256.
- `CancellationSignal`은 협조적(쓰기 전 확인). 실패는 문서를 바꾸지 않는다.
- 시트 파트 안의 조건부 서식·데이터 유효성은 모델에 없어 편집 시 사라질 수 있고 `meta.unsupported`로 보고된다.

## 검증

- 단위 테스트: `packages/xlsx/test/browser-codec.test.ts`(19) · `browser-engine.test.ts`(22)
- 교차 검증: ExcelJS가 만든 `fixtures/xlsx/demo-workbook.xlsx`를 브라우저 리더가 읽어 차이 0건,
  브라우저가 만든 파일을 ExcelJS가 읽어 차이 0건(양방향)
- 외부 검증(수동): openpyxl 3.1.5로 값·수식·캐시·서식·병합·틀 고정 확인
- 스키마 검증: `npm run qa:ooxml` — Open XML SDK 3.5.1로 산출물 valid · 부정 통제 invalid 확인
- E2E: `tests/e2e/workbench-xlsx.spec.ts` — 열기/편집/저장/재개방, 드래그&드롭, 형식 거부, 명령 패널, 외부 요청 0건
