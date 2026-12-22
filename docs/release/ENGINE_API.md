# ENGINE API — R1.1 RC

**PKPilot0026 — Office Standalone** · Office Common Engine 사용 설명서
계약 **v1.1.0** (`rc-frozen`, 2026-12-21) · 함수 **103개** (PPTX 46 · DOCX 37 · XLSX 20)
전체 함수 목록·보존 등급·미지원 기능은 [`CAPABILITY_MATRIX.md`](./CAPABILITY_MATRIX.md)에 있다.

이 문서는 **엔진을 쓰는 쪽**(Workbench·Desktop·CLI·Agent)이 알아야 하는 표면만 다룬다.
내부 구현(OPC 파서·XML 편집 전략)은 [`../engineering-a/wo-0006/ENGINEERING_REPORT.md`](../engineering-a/wo-0006/ENGINEERING_REPORT.md)에 있다.

---

## 1. 엔트리 포인트와 런타임

엔진은 **바이트 입력·바이트 출력**만 안다. 파일 경로·다운로드·네이티브 다이얼로그는
다운스트림 어댑터의 책임이다.

| 용도 | import | 비고 |
| --- | --- | --- |
| PPTX 열기·편집 | `@pkpilot0026/pptx` → `PptxDocument`, `pptxEngine` | DOM·`fs` 비의존 |
| DOCX 열기·편집 | `@pkpilot0026/docx` → `DocxDocument`, `docxEngine` | 동일 |
| XLSX 열기·편집(B) | `@pkpilot0026/xlsx/session` → `XlsxDocument`, `xlsxEngine` | 계약 세션 |
| PPTX 생성 | `@pkpilot0026/pptx/create` → `createPptx(spec)` | `pptxgenjs` (별도 엔트리) |
| DOCX 생성 | `@pkpilot0026/docx/create` → `createDocx(spec)` | `docx` (별도 엔트리) |
| Node 런타임 | `@pkpilot0026/node-adapter` | 경로 IO·포맷 판별·구조화 오류 |
| Agent 도구 | `@pkpilot0026/mcp-adapter` | manifest → `tools/list` 83개 |
| CLI | `apps/cli` (`hd2lab-office`) | 20명령, 헤드리스 |

생성 라이브러리를 루트 엔트리에 넣지 않은 이유: 브라우저 번들에 `pptxgenjs`·`docx`를
끌어들이지 않기 위해서다. 생성이 필요 없는 화면은 루트 엔트리만 import하면 된다.

```ts
import { PptxDocument } from '@pkpilot0026/pptx';
const doc = PptxDocument.open(bytes);        // PPTX가 아니면 던진다(INVALID_PACKAGE)
```

---

## 2. 문서 생명주기

```
open/create ──▶ inspect ──▶ execute(명령) ──▶ … ──▶ export
   │                │             │                    │
   │                │             └─ 실패하면 문서 무변경   └─ 변경 없으면 입력 바이트 그대로
   └─ DocumentIdentity(호출자가 id 발급)      Revision(콘텐츠 주소)
```

### 2.1 열기 · 생성

```ts
import { DocxDocument } from '@pkpilot0026/docx';
const doc = DocxDocument.open(bytes, { documentId: 'doc:report:2026-12-11' });

import { createPptx } from '@pkpilot0026/pptx/create';
const created = await createPptx({ title: '분기 보고', slides: [{ title: '요약', bullets: ['매출 +12%'] }] });
```

- `documentId`는 **호출자가 발급**한다. 엔진은 `contentHash`로 검증만 한다(저장 후 재열기에서 정체성이 흔들리지 않도록).
- `validatePackage: true`(기본)면 열 때 OPC 구조를 검증한다. 손상 문서는 구조화 오류로 거부된다.
- 생성 요청도 입력 스키마로 검증한 뒤 라이브러리를 부른다 — 스키마 위반은 `INVALID_REQUEST`.

### 2.2 조회

```ts
const inventory = doc.inspect();
inventory.identity;      // { documentId, documentType, contentHash, byteLength, source? }
inventory.revision;      // { revision: 'sha256:ab12…:53860', byteLength, parentRevision?, at }
inventory.parts;         // [{ partName, bytes, sha256, kind: 'xml' | 'binary' }]
inventory.objects;       // [{ object: { partName, kind, locator, objectId? }, text?, ref?, attributes? }]
inventory.validation;    // { ok, errors, warnings?, stats: { danglingRelationships, macroParts, signatureParts, … } }
inventory.unsupported;   // [{ feature, partName?, action: 'preserved' | 'ignored' | 'blocked', detail? }]
```

### 2.3 실행

```ts
const result = await doc.execute({
  functionId: 'docx.text.set',
  request: { kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: '수정된 본문' },
  expectedRevision: doc.revision.revision,   // 선택 — 값이 다르면 STALE_REVISION
});
```

모든 호출은 같은 봉투를 돌려준다.

```ts
type ExecutionResult<T> =
  | { ok: true;  value: T; document?: Uint8Array; meta: ExecutionMeta }
  | { ok: false; error: OperationError;             meta: ExecutionMeta };
```

`meta`에는 `functionId`·`functionVersion`·`documentType`·`revisionBefore/After`·
`bytesBefore/After`·`durationMs`·`changedParts`·`unsupported`가 있다.

> **불변식**: `meta.changedParts`에 없는 파트는 입력과 **바이트 동일**하다. 성공 응답의
> `changedParts`는 "내가 무엇을 건드렸는지"의 정확한 목록이고, 실패 응답에서는 항상 빈 배열이다.

#### 버전 표기 규칙

- `CONTRACT_VERSION`은 **계약 전체**(포맷·공통 타입·함수 집합·스키마 ID 체계)의 버전이다. R1.1 개정본은 `1.1.0`이다(R1.1-RC1 후보 게이트에서 `CONTRACT_FREEZE.status = 'rc-frozen'`, `frozenAt: '2026-12-21'`으로 동결).
- `FunctionIdentity.version`과 실행 메타 `meta.functionVersion`은 **함수 하나의 버전**이다. v1.1.0에서 새로 추가되는 26개 함수를 포함해 새 함수의 첫 구현 버전은 `'1.0.0'`이고, 기존 77개 함수의 카탈로그 버전도 `'1.0.0'`을 유지한다. 함수 자체의 동작·스키마가 의미 있게 바뀔 때만 이 값을 올린다.
- `functionVersion`은 `CONTRACT_VERSION`을 따라가지 않는다(함수 자체 버전과 계약 전체 버전은 독립). `CONTRACT_FREEZE.version`과 `FormatFunctionManifest.contractVersion`은 `CONTRACT_VERSION`과 같아야 하며 gate-a6가 검증한다. 함수 manifest 항목의 `version`은 `FunctionIdentity.version`(함수 자체 버전)이다.
- 참고: DOCX 엔진의 기존 실행 메타 `functionVersion`은 v1.0.0부터 함수 자체 버전 `1.2.0`을 쓰고 있다(계약 버전과 무관 — 위 규칙대로 독립). 새 R1.1 함수의 `functionVersion`은 `'1.0.0'`이다.

### 2.4 내보내기

```ts
const out = await doc.export();   // 변경이 없으면 입력 Uint8Array 그대로(No-op 보존)
```

`export()`는 실패하지 않는다. 내보낸 바이트의 sha256 앞 12자와 길이가 곧 `revision`이다.

---

## 3. 정체성 · 리비전 · 참조

| 개념 | 형식 | 규칙 |
| --- | --- | --- |
| `DocumentIdentity` | `{ documentId, documentType, contentHash: 'sha256:<64hex>', byteLength }` | `contentHash`는 **받은 그대로**의 패키지 해시 |
| `DocumentRevision` | `sha256:<12hex>:<byteLength>` | 내보낸 바이트와 항상 일치(CC-05). 런타임이 달라도 같다 |
| `ObjectIdentity` | `{ partName, kind, locator, objectId? }` | `kind`가 로케이터 키 집합을 정한다 |
| `ref` (Stable Reference) | `pkref1:<format>:<kind>:<partName>?<k=v&…>` | 문서 내용에 대한 주소 — 리비전과 함께 검증한다 |

참조 수명주기(`ref.check`)는 `valid` / `moved` / `invalidated` 중 하나를 돌려준다.
`moved`는 `canonicalRef`를 함께 주고, `invalidated`를 `found: true`로 바꾸지 않는다.

참조 지문은 발급 시점의 객체 신원 값이며 세션 메모리에만 남는다(문서에 쓰지 않는다).
DOCX 표(`table`)는 `objectId`가 없으므로 **구조 요약 `행×열:첫 셀 텍스트`**(예: `10x4:항목`)를
지문으로 쓴다(`inspect()`의 표 `text`와 `attributes.{rows,cols,firstCellText}`, `resolveReference()`의 `text`).

- 앞에 새 표가 생겨 `table=0` 주소가 다른 표를 가리키면, 예전 지문과 일치하는 표를 문서 안에서 찾아
  유일하면 `moved`(+`canonicalRef`, 예: `table=1`), 여럿이면 `invalidated(ambiguous)`로 판정한다 — 새 표를
  `valid`로 오판하지 않는다.
- 첫 셀 텍스트가 바뀌는 등 구조 지문이 달라지면 같은 주소라도 `invalidated`로 판정하며 `valid`로 남지 않는다.
  `ref`로 대상을 실제로 바꾼 성공 실행은 그 ref의 세션 지문을 현재 구조로 갱신하므로 연이은 ref 편집이 이어진다.
  주소(인덱스)로 바꾼 뒤에는 `ref.check`/`ref.refresh`로 다시 확인해야 한다.
- 한계: 지문 장부는 세션 메모리에만 있다. 현재 DOCX 계약 함수에는 표 삽입·삭제가 없어 한 세션 안에서 표 인덱스
  이동이 일어나지는 않으며, 세션을 넘긴 기존 ref는 지문 없이 주소로만 해석된다(R2.0 에이전트의 세션 간 ref
  재사용에는 지문 전달·저장 설계가 따로 필요하다).

---

## 4. 오류 계약

엔진은 **던지지 않고 돌려준다**(열기 단계의 `PackageError` 제외). 모든 코드는 11종이며
`documentUnchanged: true`다 — 실패는 부분 쓰기를 남기지 않는다.

| 코드 | 복구 가능 | 의미 |
| --- | :---: | --- |
| `INVALID_PACKAGE` | — | ZIP/OPC 구조가 깨졌거나 필수 파트가 없다 |
| `INVALID_REQUEST` | 예 | 요청이 입력 JSON Schema를 만족하지 않는다 |
| `PART_NOT_FOUND` | 예 | 지목한 파트가 없다 |
| `TARGET_NOT_FOUND` | 예 | 로케이터가 객체를 찾지 못했다 |
| `AMBIGUOUS_TARGET` | 예 | 로케이터가 둘 이상을 가리킨다 |
| `UNSUPPORTED_VALUE` | 예 | 값을 OOXML로 표현할 수 없다(제어 문자·길이 초과) |
| `UNSUPPORTED_FEATURE` | — | 이 엔진 버전이 모델링하지 않는 기능 |
| `BATCH_CONFLICT` | 예 | 배치 안의 두 명령이 같은 객체/파트를 건드린다 |
| `STALE_REVISION` | 예 | 호출자가 읽은 뒤 문서나 객체가 바뀌었다 |
| `LIMIT_EXCEEDED` | — | 페이로드·파트 수·크기 한도 |
| `INTERNAL` | — | 내부 실패(패키지는 롤백되고 그대로 보고) |

런타임 계층 오류는 별도 코드로 감싼다: `RUNTIME_IO_NOT_FOUND`·`RUNTIME_IO_DENIED`·
`RUNTIME_IO_INVALID`·`RUNTIME_INVALID_CONTAINER`·`RUNTIME_UNSUPPORTED_FORMAT`·
`RUNTIME_UNAVAILABLE`·`RUNTIME_INTERNAL`. 엔진 오류는 `stage: 'engine'` + `engineCode`로
보존되므로 어느 계층이 실패했는지 호출자가 구분할 수 있다.

---

## 5. 트랜잭션 · 배치 · Undo/Redo

### 5.1 트랜잭션 (스테이징 → 커밋/중단)

```ts
const tx = doc.transactionBegin();                        // { transactionId, state: 'open', … }
doc.transactionApply({ transactionId: tx.transactionId, operationId: 'op-1',
  functionId: 'pptx.text.set', request: { slideIndex: 1, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'TX' } });
const status = doc.transactionStatus({ transactionId: tx.transactionId });
doc.transactionCommit({ transactionId: tx.transactionId });   // 성공한 변경만 반영
// 또는 doc.transactionAbort({ transactionId });              // 시작 상태의 바이트·리비전 복원
```

- `apply`는 문서를 쓰지 않고 **스테이징**만 한다. 중간 상태는 `doc.revision`에 반영된다(이후 `abort`가 되돌린다).
- `apply` 응답의 `result`는 **중첩 `ExecutionResult`**다. 바깥 `changedParts`·`revision`과 함께 `meta`를 재구성한다.
- 트랜잭션 안에 `*.transaction.*`/`*.batch.*`를 넣을 수 없다(`INVALID_REQUEST`).

### 5.2 배치 (원자성 · 충돌 검사)

```ts
await doc.execute({
  functionId: 'pptx.batch.execute',
  request: {
    batchId: 'batch-1',
    atomicity: 'all-or-nothing',   // 기본값
    conflictScope: 'object',       // 기본값(생략 시 'object'). 'part'는 같은 파트 충돌까지 본다
    operations: [
      { operationId: 'a1', functionId: 'pptx.slide.add', request: {} },
      { operationId: 'a2', functionId: 'pptx.slide.add', request: {} },
    ],
  },
});
```

- `results[i]`는 **보낸 `operations[i]`의 결과**다(순서 보장).
- `all-or-nothing`은 한 명령이라도 실패하면 커밋 전 파트·리비전을 복원하고, 실행하지 않은 명령을 `skipped`로 보고한다.
- `conflictScope: 'part'`는 같은 **기존 파트**를 두 명령이 건드릴 때 `BATCH_CONFLICT`다.
  새 파트를 만드는 **append-only 생성 연산**(`pptx.slide.add`·`pptx.slide.duplicate`)은 기존 파트를
  대상으로 하지 않으므로 충돌 키가 없다 — 두 장 추가는 정상 커밋된다(WO-0006A A610).
- 삭제·이동은 기존 인덱스 주소를 무효화하므로 같은 파트 충돌로 남는다. 인덱스가 밀리는 상황을
  피하려면 `conflictScope:'object'`(기본)로 보내고 `expectedRevision`을 함께 쓰는 편이 안전하다.

### 5.3 Undo/Redo

```ts
doc.undo();   // { ok, direction: 'undo', revisionBefore, revisionAfter, changedParts, history }
doc.redo();
doc.historyState();   // { canUndo, canRedo, undoDepth, redoDepth, revision }
```

히스토리는 Common Engine이 소유한다(깊이 100). UI가 별도 히스토리 엔진을 만들지 않는다.

---

## 6. 능력 보고 · 스키마 export · 런타임 어댑터

### 6.1 Capability / 미지원

```ts
const capability = await doc.execute({ functionId: 'pptx.capability.inventory', request: {} });
```

`Capability`는 `supports[]`·`preserves[]`·`preservation`(`byte-preserving` | `part-preserving` |
`semantic`)·`idempotent`·`requiresFullParse`·`creates`를 보고한다. 미지원 기능은 성공 응답의
`meta.unsupported`에 실린다(`policy: 'preserve-and-report'`). **미지원 객체를 편집 과정에서 지우지 않는다.**

### 6.2 함수 manifest (기계 가독 스키마)

```ts
import { PPTX_MANIFEST } from '@pkpilot0026/pptx';
PPTX_MANIFEST.functions[0].input.schema;   // 엔진 execute()가 쓰는 바로 그 스키마 객체
PPTX_MANIFEST.digest;                      // 자기 자신을 뺀 정규 JSON의 sha256
```

manifest는 `functions[]`·`functionIds[]`·`digest`·`contractVersion`을 담고, 엔진과 어긋나면
`validateFormatManifest()`가 위반 11종으로 보고한다. 함수 수·digest는 `CAPABILITY_MATRIX.md`와
`RELEASE_MANIFEST.json`에 고정되어 있다.

#### R1.2 추가 함수 메모 (Contract v1.2.0 `amending`)

> R1.2-RC1 후보 고정 전 초안이다. 함수 수·매니페스트·`CAPABILITY_MATRIX.md`는 후보 고정 게이트의 생성기 재실행으로 갱신한다.

- `xlsx.styles.compact` — 미참조 `cellXfs`만 제거하고 전 시트의 `s` 참조를 재매핑한다. `s` 속성이 없는 `<c>`는 암묵적으로 `cellXfs[0]`을 쓰므로 **xf 0(기본 서식)은 항상 유지**한다. `<row s>`는 `customFormat="1"`일 때만 참조로 세고 재매핑한다.
- `pptx.render.inspect` · `docx.render.inspect` — 렌더 속성 읽기 전용 조회(`mutates: false`). 출력 스키마는 최상위 필드만 물질화되어 있다(§7 한계 참조).

### 6.3 런타임 어댑터

```ts
interface RuntimeAdapter {
  kind: 'node' | 'browser' | 'worker' | 'tauri-webview' | 'unknown';
  capabilities: { readPath: boolean; writePath: boolean; nativeFileDialog: boolean; download: boolean; worker: boolean };
  engines: Partial<Record<DocumentFormat, OfficeEngine>>;   // 런타임별 엔진 fork 금지
  io: RuntimeIO | null;                                     // 브라우저는 null
  formats(): DocumentFormat[];
  open(format, input, options?): Promise<DocumentSession>;
}
```

Node는 `readPath`·`writePath`가 참이고, 브라우저는 `io: null` + File API로 같은 계약을 만족한다.
계약이 경로 IO를 **선택(`| null`)** 으로 둔 이유는, 런타임이 할 수 없는 일을 계약이 요구하지 않기 위해서다.

### 6.4 헤드리스 · CLI · Agent

```ts
import { invokeFunction, runHeadlessPlan } from '@pkpilot0026/core';
const call = await invokeFunction(session, { functionId: 'pptx.text.find', request: { text: 'x' } });
```

- `invokeFunction`은 모든 런타임의 유일한 실행 함수다(내부적으로 `session.execute()`).
- `runHeadlessPlan`은 호출 연쇄 + 최종 export를 한 번에 하고 `exportDigest`를 남긴다.
- CLI(`hd2lab-office`) 20명령: `catalog`·`functions`·`manifest`·`schema`·`tools`·`inspect`·`export`·
  `slides`·`find`·`replace`·`exec`·`refs`·`resolve`·`check`·`capability`·`layout`·`chart`·`template`·
  `batch`·`tx`·`create`. 실패는 `{ ok:false, error:{ code, … } }` JSON이고 종료 코드는 64(사용법)/65(실행)/66(입력)이다.
- Agent/MCP 도구는 manifest에서 자동 생성된다(83개). 도구 이름 = 함수 id, 호출은 `invokeFunction` 경유.
  MCP **서버**는 R2.0 범위이며 이 릴리스에 없다.

---

## 7. 호환성 · 한계

| 항목 | R1.1 RC 상태 |
| --- | --- |
| 계약 버전 | **1.1.0** (R1.1 개정, 승인 `#issuecomment-7887858525`) — R1.1-RC1 `status: 'rc-frozen'`·`frozenAt: '2026-12-21'`. R1.0 `1.0.0` 동결 기록은 `CONTRACT_FREEZE_HISTORY`에 보존 |
| 비호환 변경 | 0.5.0 → 1.0.0 사이 시그니처·스키마 변화 **0건**(`freeze.ts`만 추가) |
| XLSX 함수 manifest | R1.1부터 있음 — 20함수, `@pkpilot0026/core`의 `XLSX_MANIFEST`·`validateXlsxManifest()`(gate-a6가 검증). R1.0에는 없었고 표면 호환은 `evidence/xlsx-contract.json`(G04) |
| Desktop(Tauri WebView) | 엔진은 런타임 무관이지만 WebView 실행·패키징 검증은 B/PO 환경(G10 **PENDING_B**) |
| 대용량 문서 | 수십 MB 문서의 시간·메모리는 미측정 |
| DOCX 표 ref 지문 | 구조 요약(`행×열:첫 셀 텍스트`) 기반 이동·변경 감지 — 세션 장부 범위이며, 세션 간 ref는 주소 해석만 한다. 표 삽입·삭제 함수는 아직 없다 |
| ZIP 타임스탬프 | 고정 mtime(1980-01-01)이라 export 바이트까지 결정론적이지만, 결정론 판정에서 비결정 메타데이터로 분류한다 |
| MCP 서버 | R2.0(비승인 범위). 도구 기술자·호출 경로만 고정 |
| `render.inspect` 출력 스키마 (R1.2) | **최상위 필드만 물질화** — `pptx.render.inspect/output@1`·`docx.render.inspect/output@1`은 최상위 필드 타입만 정의하고 변경안 §3.3·§4.3의 상세 구조(`ColorSpec`·`transform`·`RunFormat` 등)는 스키마에 넣지 않았다. 사유: docx 출력이 일반 레코드 기반이고 2개 포맷의 중첩 타입을 전부 물질화·검증하는 작업이 WO-PK0026-R12-HOLD-01 범위 대비 크고 위험하다. 계획: Acting PO Futaba 판정 후 R1.2-RC1 후보 고정 전 상세 스키마 물질화 여부를 확정한다 |
| `JsonSchema.uniqueItems` | R1.2 입력 스키마(`render.inspect`의 `include`)에 선언하지만 계약 검증기(`validateSchema`)는 배열 항목 유일성을 강제하지 않는다(문서화된 힌트). MCP·외부 소비자는 별도 검증이 필요하다 |

문의·결함 보고는 `docs/engineering-a/wo-0006/HANDOFF_TO_B.md`의 채널을 따른다.

---

## 8. R1.3 추가 함수 메모 (Contract v1.3.0 `amending`)

> R1.3-RC1 후보 고정 전 초안이다. 함수 수·매니페스트·`CAPABILITY_MATRIX.md` 갱신은 후보 고정 게이트에서 생성기 재실행으로 한다.

R1.3은 기존 106함수를 그대로 두고 **12함수**를 더한다(합계 118 = PPTX 51 · DOCX 42 · XLSX 25). 상세 요청/응답 필드·의미론·안전 실패는 [`../engineering-a/wo-r13-a/README.md`](../engineering-a/wo-r13-a/README.md)에 있다.

- **XLSX**: `xlsx.rows.insert` · `xlsx.rows.delete` · `xlsx.cols.insert` · `xlsx.cols.delete` — 1부터 시작하는 `at`·`count`(기본 1). 셀·수식 참조·병합·열 너비를 이동하고 `#REF!` 규칙을 따른다. 함수명(`LOG10(`·`LOG2(`·`DEC2BIN(` 등)·한글/따옴표 시트 참조는 보존하고, 외부·3D·구조화 참조 등 해석할 수 없는 참조는 `UNSUPPORTED_FEATURE`(`details.reason: 'unsupported-formula-reference'`)로 거절한다(문서 무변경). 시트에 표·조건부 서식·데이터 유효성·자동 필터·하이퍼링크·그림·보호·확장이 있거나 다른 파트가 대상 시트를 참조하면 `UNSUPPORTED_FEATURE`로 거절한다(문서 무변경).
- **XLSX 기본 서식(R1.3 핀셋 additive)**: `xlsx.range.style` 입력 `CellStylePatch`가 기존 7필드에 선택 필드 `fontFamily`(≤64자)·`fontSizePt`(1–409pt)·`border`(`{all?, top?, right?, bottom?, left?}`: `thin|medium|thick|dashed|dotted|double|null`, `color?` `#RRGGBB|null`)를 더한다(생략=유지, `null`=해제). 기본 글꼴(워크북 font 0)과 같은 글꼴명/크기는 모델에 남기지 않는다. 면별 다른 색·대각선·세로 정렬·패턴/그라데이션 채움은 R1.3 범위 밖이다.
- **PPTX**: `pptx.shape.add`(기본 도형 9종) · `pptx.shape.setFill`(solid/none) · `pptx.shape.setLine`(color/widthPt/none) · `pptx.text.format`(문단 정렬·런 글꼴/크기/굵기/기울임/밑줄/색/글꼴명). 그림·표 프레임·그룹에는 채우기/선/텍스트 서식을 적용하지 않는다(`UNSUPPORTED_FEATURE`).
- **DOCX**: `docx.paragraph.format`(정렬·pStyle·런 글꼴 서식) · `docx.pageBreak.insert` · `docx.table.insertColumn` · `docx.table.deleteColumn`(병합 셀이 있는 표는 `UNSUPPORTED_FEATURE`).
- 모든 신규 함수는 기존 undo/redo·트랜잭션·배치 경로를 그대로 사용한다.
