# HANDOFF TO PICKLE A — WO-0001B 기준선 인수인계

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle B → Pickle A |
| 기준 커밋 | `beta` (WO-0001B 머지 후) |
| 범위 | B가 확정한 브라우저 XLSX 엔진 표면, A가 올릴 계약·OPC와의 접점, B108(PPTX) 대기 조건 |
| 수정 금지 영역 | `packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/mcp` (B는 건드리지 않았다) |

---

## 1. B가 확정한 것 (A가 그대로 위에 얹으면 되는 것)

### 1.1 XLSX 엔진 공개 표면 — `packages/xlsx/src/browser`

| export | 시그니처 | 비고 |
| --- | --- | --- |
| `openWorkbook` | `(bytes: Uint8Array, fileName: string) => Promise<{ workbook, probe, bytes, durationMs }>` | 실패는 `WorkbookOpenError(code)` |
| `exportWorkbook` | `(workbook, { fileName?, verify? }) => Promise<ExportReport>` | 쓰기→검증→재개방 비교. 실패는 `WorkbookExportError(stage)` |
| `readXlsxBrowser` / `writeXlsxBrowser` | `Uint8Array ↔ Workbook` | 순수·동기(쓰기), DOM/fs 비의존 |
| `probeFormat` / `assertXlsx` | `(bytes, fileName?) => FormatProbe` / throw `XlsxFormatError` | 코드 `not-zip`·`not-opc`·`not-xlsx`·`extension-mismatch` |
| `browserXlsxCodec` | `XlsxCodec`(기존 계약) | 저장 시 캐시 수식 재계산 |
| `runCommand` / `COMMAND_SPECS` | 명령 실행 + `CommandResult` | UI 비의존, 부수 효과는 `artifacts` |

모델(`src/model.ts`)과 `XlsxCodec`(`src/codec.ts`) 계약은 WO-0000B 그대로다 — A의 계약이
와도 B의 모델 변경은 필요 없다.

### 1.2 읽기/쓰기 규약 (A가 리더를 만들 때 맞춰야 하는 것)

1. 병합 슬레이브 셀은 모델에서 비운다(앵커만 값).
2. 행은 `<dimension>` 마지막 열까지 `null`로 채운다(사각형).
3. 공유 수식은 마스터 기준 상대 참조 이동으로 셀별 수식으로 푼다.
4. 날짜는 시리얼 숫자 유지 + `numFmt` 보존(모델에 날짜 타입 없음).
5. 셀 메모는 읽지 않는다(저장 시 경고).
6. 저장 시 `calcPr fullCalcOnLoad="1"`.

## 2. A의 Gate A0 산출물에 요청하는 계약(제안)

B가 `packages/xlsx/src/browser`에 임시로 둔 타입들이다. A가 `packages/contracts`에 올리면
B는 그 타입으로 교체하고 import 경로만 바꾼다.

### 2.1 형식 탐지 결과

```ts
// packages/contracts (제안)
export type ProbeFormat = 'xlsx' | 'pptx' | 'docx' | 'zip' | 'unknown';

export interface FormatProbe {
  readonly format: ProbeFormat;
  readonly extension: string | null;
  readonly extensionMatches: boolean | null;
  readonly isZip: boolean;
  readonly hasContentTypes: boolean;
  readonly mainPart: string | null;      // 'xl/workbook.xml' | 'ppt/presentation.xml' | 'word/document.xml'
  readonly contentType: string | null;
  readonly reason: string;
}
```

### 2.2 공용 실행 결과 구조 (Command Execution Test Panel)

```ts
// packages/contracts (제안) — 현재 packages/xlsx/src/browser/command.ts의 타입과 동일
export interface CommandResult {
  readonly id: string;
  readonly command: string;
  readonly label: string;
  readonly status: 'ok' | 'error';
  readonly startedAt: string;      // ISO-8601
  readonly finishedAt: string;
  readonly durationMs: number;
  readonly summary: string;
  readonly data: Record<string, unknown>;   // JSON 직렬화 가능
  readonly warnings: readonly string[];
  readonly error?: { readonly code: string; readonly message: string };
}

export interface CommandArtifact {
  readonly fileName: string;
  readonly bytes: Uint8Array;
  readonly mediaType: string;
}
```

워크벤치 `CommandPanel`은 이 구조만 알기 때문에, 계약이 바뀌어도 UI 수정 없이 맞출 수 있다.

### 2.3 문서 엔진 일반화 (B108 착수 시 필요)

B는 PPTX를 붙일 때 XLSX와 같은 명령·같은 화면을 쓰려고 아래 형태를 가정하고 있다.

```ts
export interface DocumentEngine<TDocument> {
  readonly format: 'xlsx' | 'pptx' | 'docx';
  readonly capabilities: CodecCapabilities;
  probe(bytes: Uint8Array, fileName?: string): FormatProbe;
  read(bytes: Uint8Array, options?: { fileName?: string }): Promise<TDocument>;
  write(document: TDocument): Promise<Uint8Array>;
}
```

A가 `PptxEngineSurface`를 올릴 때 위 형태로 감쌀 수 있는지만 보장해 주면, B는
`apps/workbench`에 `engineRegistry`(포맷별 엔진)를 추가하고 명령 세트만 확장한다.

## 3. A의 `PartStore`·`opc`와 만나는 지점

B의 라이터는 지금 **12개 파트를 직접 조립**한다. 즉 원본 파일에 있던 비대상 파트(테마·차트·
이미지·메모·조건부 서식)는 저장 시 **버려진다**(Gate B1 범위). A의 `PartStore`가 들어오면
다음처럼 바꾼다.

1. 읽기: `readZip()` 결과(모든 파트)를 `PartStore`에 넣고, 모델은 표현 계층만 담는다.
2. 쓰기: B가 생성/수정한 파트만 `PartStore`에 덮어쓰고, 나머지는 **원본 바이트 그대로** 다시 쓴다
   → A의 "비대상 OPC 파트 페이로드 바이트 동일" 기준을 만족.
3. `[Content_Types].xml`·`_rels`는 파트 증감에 맞춰 A의 OPC 계층이 갱신한다.

B는 `zip.ts`·`writer.ts`를 `PartStore` 위에서 다시 얇게 감쌀 준비가 되어 있다
(`writeXlsxParts`가 파트 목록을 그대로 돌려주므로 매핑이 단순하다).

## 4. B108 — PPTX 통합 대기 조건 (BLOCKED 기록)

`beta` `136361f` 시점 확인 결과:

| 확인 | 결과 |
| --- | --- |
| `packages/pptx/src/index.ts` | 상수 2개(`PPTX_SCAFFOLD_VERSION`, `PPTX_PRESENTATION_PART`) + 주석뿐 |
| `packages/contracts` | `DocumentFormat`·`FORMAT_DESCRIPTORS`·`CONTRACTS_SCAFFOLD_VERSION`뿐 |
| `fixtures/pptx` | README 예약만 |

그래서 B108은 **BLOCKED (awaiting Pickle A PPTX Engine)**로 QA·엔지니어링 리포트에 기록했고,
워크벤치 검사기에도 `B108 BLOCKED`로 표시했다. Stub이나 허위 PASS는 만들지 않았다.

### B가 B108을 받을 준비 목록

- [ ] `packages/pptx`에 실제 리더/라이터(슬라이드 트리·도형·텍스트 런) + `fixtures/pptx/*.pptx`
- [ ] `FormatProbe.mainPart`가 `ppt/presentation.xml`로 판정되는지(현재 탐지기는 이미 pptx ContentType을 인식)
- [ ] `PptxEngineSurface`(또는 위 `DocumentEngine` 호환 래퍼)
- [ ] 슬라이드 썸네일/프리뷰 경로(워크벤치가 쓸 중간 모델)
- [ ] 계약에 `CommandResult`·`CommandArtifact`가 올라오면 B가 import 경로 교체

B 몫(대기 중 미리 준비 가능): 워크벤치 `engineRegistry`, 툴바 포맷 전환, PPTX용 명령 세트
(`list-slides`·`read-shape`·`export-pptx`), E2E 시나리오.

## 5. 테스트·경계 (A도 같은 규칙을 지켜야 한다)

1. `packages/*/src`는 DOM·Node API 비의존(`tests/core/purity.test.ts`가 강제).
2. Node 전용 코드는 `src/<driver>`에 두고 패키지 `tsconfig.json`의 `exclude` + `tsconfig.node.json`의 `include`로 분리.
3. 입출력은 `Uint8Array`만.
4. 네트워크 호출 금지(`tests/core/offline.test.ts`) — 엔진·워크벤치 소스 스캔.
5. CI는 Node 20·24 매트릭스. 새 패키지가 Node 24 전용 API를 쓰면 20 잡이 깨진다.

## 6. B가 남긴 알려진 한계 (A가 이어받을 것)

| 항목 | 현재 | 필요 시점 |
| --- | --- | --- |
| 원본 파트 보존(테마·차트·이미지·메모) | 버려짐 | A `PartStore` + Gate B2 |
| 차트·조건부 서식·이미지·데이터 유효성 모델 | 없음 | Gate B2 |
| 셀 메모 저장 | 읽기만 | Gate B2 |
| 날짜 타입 | 시리얼 숫자 | 모델 확장 시 |
| 수식 전체 재계산 | 부분집합(10함수) | Gate A0 코어 재계산 엔진 |
| 되돌리기 | 없음(모델 불변이라 스냅샷으로 추가 가능) | Gate B2 |
| Excel/LibreOffice 실물 대조 | NOT TESTED(컨테이너에 오피스 없음) | 배포 후 수동 확인 |

## 7. 인수 체크리스트

- [ ] `npm ci && npm run typecheck && npm test && npm run build` 통과 (Node 20/24)
- [ ] `packages/xlsx/src/browser/command.ts`의 `CommandResult`를 `packages/contracts`로 옮기고 B에 알려 주기
- [ ] `PartStore` 공개 타입 확정(파트 열거·원본 바이트·쓰기 보존 정책)
- [ ] `XlsxEngineSurface`/`PptxEngineSurface` 시그니처 확정
- [ ] `fixtures/pptx` 실물 파일 추가 + `tests/core/scaffold.test.ts` 갱신
- [ ] `main` 병합은 PO 승인 후에만
