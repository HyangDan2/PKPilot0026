# HANDOFF TO PICKLE A — WO-0000B 기준선 인수인계

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle B → Pickle A |
| 기준 커밋 | `beta` (WO-0000B 머지 후) |
| 범위 | 디렉터리·경계 규약·B004 PoC 결과·A가 이어받을 지점 |

---

## 1. A가 그대로 이어받는 것 (placeholder → 구현)

| 경로 | 현재 상태 | A가 할 일 |
| --- | --- | --- |
| `packages/contracts` | `DocumentFormat`·`FormatDescriptor` 상수만 | 실제 문서 모델 계약, `PartStore`·`XlsxEngineSurface` 계약 추가 |
| `packages/core` | `RuntimeContract` 상수만 | 공용 파이프라인(스트림·오류·진행률·취소) |
| `packages/opc` | `[Content_Types].xml` 상수만 | ZIP 엔트리 순회, `_rels` 해석, 파트 쓰기 |
| `packages/pptx` · `packages/docx` | 파트 경로 상수만 | 리더/라이터, 프리뷰용 중간 모델 |
| `apps/cli` | 진입점·종료 코드 | `hd2lab-office` 명령 |
| `adapters/mcp` | 상수만 | MCP 도구 노출 |
| `fixtures/pptx` · `fixtures/docx` | README 예약 | 실제 픽스처 |

`packages/contracts/src/index.ts`는 **일부러 최소**로 두었다. 계약을 여기서 확장하지 말고
Gate A0 산출물로 교체해 달라(중복 정의 방지).

## 2. 지켜야 하는 경계 (테스트가 강제한다)

1. `packages/*/src`는 **DOM 비의존**: `tsconfig.base.json`의 `lib`에 `DOM`이 없다.
2. **Node.js 비의존**: `node:*`, `fs`, `path`, `process`, `Buffer`, `document`, `window` 금지.
   `tests/core/purity.test.ts`가 위반 시 빌드를 깬다.
3. 예외는 `packages/xlsx/src/exceljs`(Node 전용 드라이버)뿐. 같은 패턴으로 Node 전용 코드가
   필요하면 `src/<driver>` 하위에 두고 `tsconfig.json`의 `exclude` + `tsconfig.node.json`의
   `include`로 분리해 달라.
4. 입출력은 `Uint8Array`만. 파일 경로·Blob·DOM은 앱/CLI 계층에서 변환한다.

## 3. B가 확정한 XLSX 계층 (A가 얹을 자리)

```ts
// packages/xlsx/src/codec.ts
export interface XlsxCodec {
  read(bytes: Uint8Array): Promise<Workbook>;
  write(workbook: Workbook): Promise<Uint8Array>;
}
```

- 모델: `packages/xlsx/src/model.ts` — `Workbook → Sheet → Cell`, `CellValue = scalar | {formula, result}`
- 순수 유틸: `address.ts`(A1 변환), `csv.ts`, `verify.ts`(`diffWorkbooks` — 왕복 검증)
- 드라이버: `src/exceljs/index.ts` (ExcelJS 4.4.0 MIT). **읽기 규약**: 병합 슬레이브 셀은 비운다.
- 데모 모델: `src/demo.ts`의 `createDemoWorkbook()` — 워크벤치와 `fixtures/xlsx/demo-workbook.xlsx`가
  같은 원천을 쓴다. 계약이 바뀌면 이 함수가 첫 컴파일 오류 지점이 된다(의도된 조기 경보).

### 3.1 A의 WO-0000A 선행 결과와 접점

A가 예고한 `fflate 0.8.4` + `fast-xml-parser 5.12.1` + `PartStore`/`XlsxEngineSurface`,
그리고 **"비대상 OPC 파트 페이로드 바이트 동일"** 원본 보존 기준에 맞춰 B 쪽은 이렇게 비워 두었다.

1. **바이트 경계가 이미 분리**되어 있어, `PartStore`가 생기면 ExcelJS 드라이버 대신
   `XlsxCodec`를 OPC 직독 구현으로 등록할 수 있다. 워크벤치는 `XlsxCodec`만 알면 된다.
2. **모델은 OPC를 모른다** — 파트 이름/관계 정보는 모델에 넣지 않았다. 원본 보존이 필요한
   메타데이터는 `PartStore`가 들고, 모델은 표현 계층으로 남긴다.
3. **왕복 계측기**가 준비되어 있다: `diffWorkbooks(expected, actual)`로 값·수식·서식 차이를 즉시
   볼 수 있으니, A가 만든 리더를 `writeXlsx` 결과에 물려 회귀 기준으로 써도 된다.
4. **CI 노드 라인**은 `20`·`24` 매트릭스다. `ooxml-validate 0.0.5`는 24 라인에서 함께 돈다.

### 3.2 아직 없는 것 (A가 먼저 만들면 좋은 것)

- `PartStore`의 공개 타입(파트 열거·원본 바이트 접근·쓰기 시 보존 정책)
- `XlsxEngineSurface`의 함수 시그니처(파싱 진입점 / 직렬화 진입점)
- 공용 오류 타입(`core`) — 지금은 각 함수가 `Error`/`RangeError`를 던진다

## 4. B004–B007 실측 요약 (A 참고)

| 항목 | 값 |
| --- | --- |
| ExcelJS 왕복 차이 | 0건 (수식 15개, 서식·병합·틀 고정·열 너비 포함) |
| 파일 크기 | 10,730 bytes (gzip 9,397) |
| write / read | 32–44 ms / 30–41 ms |
| 2,001행 × 6열 | 161 ms, 88,967 bytes |
| 라이선스 | exceljs MIT, docx-preview Apache-2.0, pptx-preview ISC, @tanstack/react-table MIT |

PPTX/DOCX 쪽은 `pptx-preview 1.0.7`(ISC), `docx-preview 0.4.1`(Apache-2.0)를 1순위 후보로
남겨 두었다. `pptxjs`는 npm 패키지가 `0.0.0`(내용 없음)이라 제외했다.

## 5. 인수 체크리스트

- [ ] `npm ci && npm run typecheck && npm test` 로컬 통과
- [ ] `packages/contracts` placeholder를 Gate A0 계약으로 교체
- [ ] `PartStore` 추가 시 `packages/opc`에 두고 purity 테스트 통과 확인
- [ ] `fixtures/pptx`·`fixtures/docx` 픽스처 추가 후 `tests/core/scaffold.test.ts` 갱신
- [ ] `main` 병합은 PO 승인 후에만
