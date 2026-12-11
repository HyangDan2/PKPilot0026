# HANDOFF TO PICKLE B — WO-0001A (Gate A1)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle A → Pickle B |
| 기준 | `beta` `950abd641edcc64e6802af670deb8056b33abf59`에서 분기한 `feat/wo-0001-a` |
| **Final SHA (`beta`)** | **`79411313728d51fbe19ff2a07b449c460df2d452`** (PR #6) — WO-0002A는 이 SHA에서 시작 |
| 계약 버전 | **`0.2.1`** (`@pkpilot0026/contracts`) — 0.2.0에서 **추가만** |
| Gate | **A1 PASS** (B Static Workbench UI 배선 1항목 이관) |
| A 소유 변경 | `packages/{contracts,core,opc,pptx}`, `apps/cli`, `tests/core`, `docs/engineering-a`, `fixtures/pptx` |
| B 소유 침범 | **없음** — `packages/xlsx`, `apps/workbench`, `apps/desktop`, `docs/engineering-b`, 루트 설정·lockfile 무변경 |

---

## 1. 계약 변경 — 추가만, 깨지는 것 없음

| 변경 | 내용 | B가 할 일 |
| --- | --- | --- |
| `CONTRACT_VERSION` | `'0.2.0'` → `'0.2.1'` | 버전 문자열을 하드코딩했다면 갱신 |
| `ObjectKind` | `'table'` 추가 | `ObjectSummary.object.kind` switch에 `table` 처리(없으면 default) |
| `DocumentValidation.stats` | 선택 필드 `duplicateRelationshipIds`·`orphanOverrides`·`macroParts`·`encrypted` | 무시해도 됨. 있으면 무결성 화면에 표시 권장 |

`PartStore`, `ExecutionResult`, `OperationError`, `DocumentSession`, `OfficeEngine`, `XlsxEngineSurface`
시그니처는 **변경 없음**. XLSX 엔진은 그대로 돈다.

---

## 2. B가 바로 쓸 수 있는 새 표면

### 2.1 계약 함수 (모두 `pptx`)

| functionId | 입력 | 출력 | 성격 |
| --- | --- | --- | --- |
| `pptx.slide.inspect` | `{ slideIndex?: number }` | `{ slides: [{ index, partName, notesPartName, shapes: PptxShapeView[] }] }` | 읽기 |
| `pptx.text.find` | `{ text, exact?, caseSensitive?, slideIndex?, shapeId?, limit? }` | `{ matches[], total, truncated }` | 읽기 |
| `pptx.text.replace` | `{ find, replace, caseSensitive?, slideIndex?, shapeId?, maxReplacements?, crossRun? }` | `{ replacements[], skipped[], partsChanged[] }` | 편집 |
| `pptx.text.set` | `{ slideIndex, shapeId?, paragraphIndex, runIndex, text, expectedText? }` | `{ partName, before, after, … }` | 편집 |
| `pptx.text.setBatch` | `{ operations[], atomicity? }` | `{ applied[], partsChanged[], failed? }` | 편집 |

`PptxShapeView`(인벤토리 항목)가 담는 것:

```ts
{
  slideIndex, partName, index, shapeId, name, description,
  elementKind: 'shape' | 'picture' | 'graphicFrame' | 'connector' | 'group',
  placeholderType, placeholderIndex,
  geometry: { x, y, cx, cy, rotation, flipH, flipV, inches: { x, y, width, height } } | null,
  text, paragraphCount, runCount,
  table: { rows, cols } | null, graphicUri, embedId,
  depth, parentShapeId,
  locator: { slideIndex, shapeId }
}
```

좌표는 **EMU(1/914400 inch)** 원값이 정본이다. `inches`는 표시용 반올림이므로 저장·비교에 쓰지 말 것.

### 2.2 TS API (Workbench가 직접 쓰는 경로)

```ts
import { pptxEngine, PptxDocument, PPTX_CAPABILITY, PPTX_FUNCTIONS } from '@pkpilot0026/pptx';

const session = await pptxEngine.open(bytes);          // 구조 검증 포함
const inventory = session.inspect();                    // 슬라이드·도형·표·런 + validation
const slideList = (session as PptxDocument).shapes(3);  // 동기 조회(렌더링용)
const result = await session.execute({
  functionId: 'pptx.text.replace',
  request: { find: 'Old', replace: 'New' },
});
const out = await session.export();                     // 변경 없으면 원본 바이트 그대로
```

- `PptxDocument.setText/setTexts/findText/replaceText/inspectSlides`는 **동기**다(엔진이 메모리에서 돈다).
  `execute()`만 `Promise`를 유지한다. UI 렌더 루프에서 동기 호출을 두려워하지 않아도 되지만,
  61파트 기준 호출당 수십 ms이므로 큰 덱에서는 도형 목록을 캐시할 것.
- `session.identity.documentId`는 **호출자(Workbench)가 발급·영속**한다. 저장 후 재열기에서 같은 id를
  유지하려면 탭/파일 단위 id를 Workbench가 들고 `open(bytes, { documentId })`로 넘겨라.

### 2.3 생성 (기존 규칙 유지)

```ts
const { createPptx } = await import('@pkpilot0026/pptx/create'); // 지연 로딩
const bytes = await createPptx({
  title: '새 문서',
  slides: [{ title: '표지' }, { title: '표', table: [['A','B'],['1','2']], notes: '노트' }],
});
```

생성 엔트리는 여전히 분리되어 있다(초기 번들에 넣지 말 것). 이제 `table`·`notes`를 지원한다.

---

## 3. Workbench 통합 절차 (Gate A1 마지막 항목)

1. **Vite alias 추가** (`apps/workbench/vite.config.ts`, B 소유):
   ```ts
   { find: '@pkpilot0026/pptx/create', replacement: pkgSource('pptx/src/create/index.ts') },
   { find: '@pkpilot0026/pptx', replacement: pkgSource('pptx/src/index.ts') },
   ```
   현재는 `@pkpilot0026/xlsx*`만 alias가 있다.
2. **파일 열기**: `<input type=file>` → `arrayBuffer()` → `Uint8Array` → `pptxEngine.open()`.
   실패는 `PackageError.code`(`INVALID_PACKAGE`, `LIMIT_EXCEEDED`)를 그대로 표시.
3. **탐색기**: `session.inspect()` 또는 `execute({functionId:'pptx.slide.inspect'})`.
   `objects`에서 `kind==='slide'|'shape'|'table'`을 트리로, `kind==='run'`을 인스펙터로.
4. **편집**: 셀/런 선택 → `pptx.text.set`. 일괄은 `pptx.text.setBatch`(`all-or-nothing` 기본).
   찾기/바꾸기는 `pptx.text.find` → `pptx.text.replace`.
5. **저장**: `await session.export()` → Blob 다운로드. **변경이 없으면 원본 바이트**이므로
   "저장할 변경 없음" 판단에 `result.meta.changedParts.length === 0`을 쓸 수 있다.
6. **상태 표시**: `meta.unsupported`(차트·노트·customXml·매크로 등)와 `inventory.validation.warnings`
   (고아 콘텐츠 타입 Override)를 "보존됨/경고" 배지로 보여 줄 것.

### 3.1 오류 → UI 매핑

| code | 의미 | UI |
| --- | --- | --- |
| `INVALID_PACKAGE` | ZIP/OPC 손상, PPTX 아님 | 파일 열기 실패 다이얼로그 |
| `INVALID_REQUEST` | 요청 스키마 위반(`details.violations`) | 입력 필드 오류 |
| `TARGET_NOT_FOUND` / `AMBIGUOUS_TARGET` | 로케이터가 없음/모호 | 선택 항목 재지정 |
| `STALE_REVISION` | 문서 또는 `expectedText` 불일치 | 새로고침 후 재시도 |
| `UNSUPPORTED_VALUE` | 제어 문자 등 OOXML 표현 불가 | 값 수정 요청 |
| `UNSUPPORTED_FEATURE` | 런 경계 치환 등 미지원 | 건너뜀 목록 표시 |
| `BATCH_CONFLICT` | 배치 내 충돌/실패 | 배치 초기화 |
| `LIMIT_EXCEEDED` | 자원 한도 | 파일 거부 |

모든 실패는 **문서를 바꾸지 않는다**(`documentUnchanged: true`).

### 3.2 하지 말 것

- 가져온 문서를 `pptxgenjs`로 다시 만들지 말 것(표·차트·이미지·노트 유실).
- `session.export()` 결과를 "변경 있음"으로 간주하고 항상 새 파일명을 만들지 말 것 — No-op이면 원본과 같다.
- Workbench에서 `PptxDocument` 내부 `pkg`에 직접 접근하지 말 것(공개 API만).

---

## 4. Gate A1에서 B에게 넘기는 것

| 항목 | 상태 | B가 할 일 |
| --- | --- | --- |
| 엔진이 B의 정적 Workbench 페이지에서 실행됨 | **확인됨** (`evidence/browser-gate-a1.json`의 `workbench`) | — |
| PPTX 탭·탐색기·인스펙터 UI | **미배선** | 위 §3 절차로 B0.2 통합에서 배선 |
| Workbench 번들 크기 | 엔진(편집) 번들 ~120KB min / ~41KB gzip(A0 측정), 생성 엔트리 별도 | 지연 로딩 유지 |
| XLSX 회귀 | 계약 추가 변경 없음, `PartStore` 동일 | 기존 테스트 그대로 |

---

## 5. A1 산출물 위치

| 산출물 | 경로 |
| --- | --- |
| 엔지니어링 보고 | `docs/engineering-a/wo-0001/ENGINEERING_REPORT.md` |
| QA 보고 | `docs/engineering-a/wo-0001/QA_REPORT.md` |
| 브라우저 증거 | `docs/engineering-a/wo-0001/evidence/browser-gate-a1.json` |
| 브라우저 재현 스크립트 | `docs/engineering-a/wo-0001/tools/browser-gate-a1.mjs` |
| CLI | `apps/cli/src/index.ts` (`hd2lab-office`) |

다음 워크오더(WO-0002A)는 **이 브랜치의 Gate A1 변경이 `beta`에 병합된 SHA**에서 시작한다.
