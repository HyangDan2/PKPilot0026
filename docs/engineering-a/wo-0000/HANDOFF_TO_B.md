# HANDOFF TO PICKLE B — WO-0000A (Gate A0)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle A → Pickle B |
| 기준 | `beta` `136361f47be205cd967fb16ec0f417e82054f394`에서 분기한 `feat/wo-0000-a` |
| 계약 버전 | **`0.2.0`** (`@pkpilot0026/contracts`의 `CONTRACT_VERSION`) |
| Gate | **A0 PASS** |

---

## 1. 계약이 확정됐다 — 여기서부터는 깨지 말 것

`packages/contracts`는 더 이상 placeholder가 아니다. 아래 이름·의미가 WO-0006A 계약 동결 대상이다.

```ts
// 문서·함수 정체성
DocumentFormat, DocumentType, FORMAT_DESCRIPTORS, CONTRACT_VERSION
FunctionIdentity, FunctionDescription
DocumentIdentity      // documentId는 호출자 발급·영속. 엔진은 contentHash로 검증만
ObjectIdentity        // partName + kind + locator (+ objectId)
DocumentRevision      // sha256:<12hex>:<byteLength>

// 스키마·오류·능력
JsonSchema, InputSchema, OutputSchema, SchemaValidationResult
COMMON_ERROR_CODES(11), ErrorDefinition, OperationError, ERROR_INVARIANTS
Capability, FeatureCapability, PreservationGrade, UnsupportedHandling, UnsupportedFeatureReport

// 실행 봉투
ExecutionMeta, ExecutionResult, BatchRequest/Result, Transaction, ExecutionContext, ExecutionLimits

// 공용 경계  ← B가 직접 구현/소비하는 부분
PartStore, RelationshipView, PartInventoryEntry
XlsxEngineSurface, RangeView, CellRef, CellValue
OfficeEngine, DocumentSession, DocumentInventory, OfficeCommand
FunctionRegistryEntry, ConformanceCheck(CC-01~CC-08)
```

### 1.1 `partName` 통일 (v0.2 breaking change)

PoC 초안의 `part` 표기를 **전부 `partName`으로 바꿨다.** 계약·구현·테스트·매니페스트가 같은 표기를 쓴다.
B 쪽에서 `part`라는 필드명을 쓰는 코드/문서가 있으면 여기서 맞춰 달라.

### 1.2 오류 코드 11종

`INVALID_PACKAGE`, **`INVALID_REQUEST`(신규)**, `PART_NOT_FOUND`, `TARGET_NOT_FOUND`, `AMBIGUOUS_TARGET`,
`UNSUPPORTED_VALUE`, `UNSUPPORTED_FEATURE`, `BATCH_CONFLICT`, `STALE_REVISION`, `LIMIT_EXCEEDED`, `INTERNAL`.

`INVALID_REQUEST`는 "요청이 스키마를 위반"이고, `UNSUPPORTED_VALUE`는 "값을 OOXML로 표현할 수 없음"이다.
둘 다 파트를 한 바이트도 쓰지 않는다.

---

## 2. B가 바로 쓸 수 있는 것

| 하고 싶은 것 | 쓰면 되는 것 |
| --- | --- |
| `.pptx` 열어 인벤토리 보기 | `PptxDocument.open(bytes).inspect()` (또는 `pptxEngine.open`) |
| `.docx` 열어 인벤토리 보기 | `DocxDocument.open(bytes).inspect()` |
| 함수 id로 실행 | `session.execute({ functionId, request, expectedRevision? })` |
| 새 문서 만들기 | `createPptx()` / `createDocx()` — **`@pkpilot0026/pptx/create`, `@pkpilot0026/docx/create`** |
| XLSX를 같은 봉투로 | `PackagePartStore` + `ExecutionResult` + `CellValue` |
| 오류를 UI에 매핑 | `operationError`, `COMMON_ERROR_CODES`의 `recoverable`·`documentUnchanged` |

### 2.1 반드시 지켜야 할 두 가지

1. **생성 엔트리는 지연 로딩.** `@pkpilot0026/pptx/create`(pptxgenjs)·`@pkpilot0026/docx/create`(docx)를
   초기 번들에 넣으면 gzip +86~123KB다. `import()`로 열 때만 부른다.
   현재 `apps/workbench/vite.config.ts`는 `@pkpilot0026/xlsx*`만 alias로 잡고 있다 — `./create` 엔트리 alias를 추가해야 한다.
2. **가져온 문서 편집에 생성 라이브러리를 쓰지 말 것.** 재생성은 표·차트·이미지·노트·헤더를 잃고
   (PPTX 61→36파트, DOCX 23→17파트) pptxgenjs 산출물은 스키마 위반 3건을 새로 심는다(PoC 실측).

---

## 3. A가 구현한 것 (요약)

- `packages/opc`: `OoxmlPackage`(ZIP·콘텐츠 타입·관계·매니페스트·구조 검증), `PackagePartStore`(계약 `PartStore` 구현),
  `scanPptxRuns`/`scanDocxRuns`, `replaceRunText`(외과적 치환), `diffManifests`, `PackageError`
- `packages/core`: 순수 SHA-256, 리비전, 실행 봉투, **JSON Schema 검증기**(ajv 없이), 자원 한도, 파트 이름 안전성, 런타임 감지
- `packages/pptx`·`packages/docx`: `PptxDocument`/`DocxDocument`(계약 `DocumentSession` 구현), 엔진 표면(`pptxEngine`/`docxEngine`),
  함수 카탈로그(`PPTX_FUNCTIONS`/`DOCX_FUNCTIONS`), 생성 엔트리
- `fixtures/pptx`·`fixtures/docx`: 복합 덱(61파트)·복합 보고서(23파트) + 기본 산출물

### 3.1 동작 규칙 (B의 UI가 기대해도 되는 것)

- `changedParts`는 **그 호출이** 바꾼 파트다. 같은 값을 다시 쓰면 `[]`이고 `revisionAfter === revisionBefore`.
- `export()`는 변경이 없으면 **입력 바이트를 그대로** 돌려준다. "저장" 버튼은 `changedParts`/revision 비교로 비활성화하면 된다.
- 실패 응답에는 문서 바이트가 없다. 문서는 바뀌지 않았고, 호출자는 같은 리비전으로 재시도할 수 있다(`recoverable`).
- `expectedRevision`을 넘기면 낙관적 잠금이 걸린다(다르면 `STALE_REVISION`).

---

## 4. B에게 요청하는 작업

| # | 요청 | 이유 |
| --- | --- | --- |
| 1 | `feat/wo-0000-a` → `beta` 병합(스쿼시 가능) 후 최신 `beta` SHA를 A에 통지 | A의 WO-0001A baseline |
| 2 | 워크벤치에 `@pkpilot0026/{pptx,docx}`(+`/create`) alias·지연 로딩 배선 | A006 "Static Workbench 연동"의 B 몫 |
| 3 | CI 야간 잡(Node 24)에 `npx ooxml-validate` 오라클 + **음성 통제** | 스키마 회귀는 파트 해시로 안 잡힌다 |
| 4 | XLSX 엔진을 `PartStore`/`ExecutionResult`로 이행할 때 `PackagePartStore` 재사용 | 계약 중복 구현 금지 |
| 5 | `package-lock.json` 변경 검토(A의 OSS 의존성 4종 추가) | 락파일은 B 소유 |
| 6 | `docs/release/`에 OSS 라이선스 표 반영(§5) | WO-0006A A605의 선행 |

---

## 5. 의존성·라이선스 (B의 SBOM/NOTICE에 필요)

| 패키지 | 버전 | 라이선스 | 도입 워크스페이스 |
| --- | --- | --- | --- |
| `fflate` | 0.8.4 | MIT | `@pkpilot0026/opc` |
| `fast-xml-parser` | 5.12.1 | MIT | `@pkpilot0026/opc` |
| `pptxgenjs` | 4.0.1 | MIT | `@pkpilot0026/pptx` (create 엔트리에서만 import) |
| `docx` | 9.16.2 | MIT | `@pkpilot0026/docx` (create 엔트리에서만 import) |

`pptxgenjs`는 런타임 의존성으로 `https@^1.0.0`(Node 코어 심, 실체는 ISC 스텁)과 `@types/node`를 끌고 온다.
기능에는 무해하지만 공급망 잡음이므로, 생성 엔트리를 서버/지연 청크로 격리하는 것을 권한다.
카피레프트 전이 의존은 0건이다(PoC 44개 패키지 실측).

---

## 6. 알려진 한계 (B의 UI 기획에 직접 영향)

- 편집 가능한 것은 **텍스트 런**(문단·표 셀·머리글/바닥글)뿐이다. 스타일·이미지 교체·차트 데이터·
  슬라이드 추가/삭제는 아직 `UNSUPPORTED_FEATURE`다(WO-0002A/0003A).
- 삭제·이동 연산이 없으므로 UI에서 "개체 삭제" 버튼을 열지 말 것.
- 실기 PowerPoint/LibreOffice 렌더 검증은 아직 없다(UNVERIFIED). 워크벤치 프리뷰(`pptx-preview`/`docx-preview`)는
  B가 채택한 별도 경로이므로, **엔진 왕복 결과와 프리뷰 렌더가 같은지**는 B 통합 QA에서 확인해야 한다.
