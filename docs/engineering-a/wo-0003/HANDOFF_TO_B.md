# HANDOFF TO PICKLE B — WO-0003A (Gate A3)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle A → Pickle B |
| 기준 (`beta`) | `6de87893ecdb4d791d157713305c12177e863e27` (WO-0002A Gate A2 + 문서 PR #12) |
| 작업 브랜치 | `feat/wo-0003-a` |
| **Final SHA (`beta`)** | **`2c5930a`** (코드 PR #16 `676ce1d` + 하드닝 PR #19) |
| 계약 버전 | **`0.4.0`** (`@pkpilot0026/contracts`) — 0.3.0에서 **추가만** |
| Gate | **A3 PASS** — 병합된 `beta`에서 394/394 테스트(B WO-0002B 43건 포함) · CI(20/24)·Playwright·Schema Oracle·Pages PASS |
| A 소유 변경 | `packages/{contracts,core,opc,pptx,docx}` 일부, `apps/cli`, `tests/core`, `docs/engineering-a`, `fixtures`(변경 없음) |
| B 소유 침범 | **없음** — `packages/xlsx`, `apps/workbench`, `apps/desktop`, `docs/engineering-b`, 루트 설정·lockfile·워크플로 무변경 |

---

## 1. 계약 변경 — 추가만, 기존 호출은 그대로 동작

| 변경 | 내용 | B가 할 일 |
| --- | --- | --- |
| `CONTRACT_VERSION` | `'0.3.0'` → `'0.4.0'` | 버전 하드코딩 시 갱신 (`catalog` CLI는 상수 사용으로 변경) |
| `ObjectKind` | `'chartSeries'`·`'layout'`·`'master'`·`'theme'` 추가 | `kind` switch에 default가 없으면 컴파일 오류 → 처리 |
| `ObjectSummary.ref` | 값이 늘어남(레이아웃·차트 시리즈 등) | 탐색기에 표시 선택 |
| `ResolvedObjectReference` | `status?`·`reason?`·`canonicalRef?`·`revision?` | 무시 가능 |
| `Transaction`(contracts/result) | `state?`·`stage?`·`status?`, `TransactionCommit.detail?` | 무시 가능 |
| `BatchResult` | `skipped?` | 실패 배치 UI에 표시 권장 |
| `JsonSchema.type` | `oneOf` 전용 스키마를 위해 **선택**으로 완화 | 기존 스키마 무영향 |
| `command.ts` | `CommandResult`·`CommandError`·`isCommandResult`·`COMMAND_RESULT_FIELDS` | **B 워크벤치 `CommandResult`를 이 타입으로 교체 가능** (필드 동일) |
| `transaction.ts` | `TransactionState`·`TransactionStatus`·`TransactionCommitResult`·`HistoryState`·`UndoRedoResult`·`BatchExecutionSummary` | 트랜잭션·Undo UI에 사용 |
| `CONFORMANCE_CHECKS` | CC-09~CC-13 추가 | 적합성 화면이 목록을 그대로 그리면 자동 반영 |

`DocumentSession`, `OfficeEngine`, `ExecutionResult`, `PartStore`, `XlsxEngineSurface` 시그니처는
**변경 없음**. B의 XLSX 엔진·워크벤치는 코드 수정 없이 395 Vitest + 18 E2E를 통과했다(최종 `beta`).

### 1.1 `CommandResult` — B 요청(§5-2) 반영

```ts
import type { CommandResult } from '@pkpilot0026/contracts';
import { toCommandResult } from '@pkpilot0026/core';

const result = await session.execute({ functionId: 'pptx.chart.setSeries', request: { … } });
const command: CommandResult = toCommandResult({
  id: crypto.randomUUID(),           // 호출자 발급(없으면 command@revision)
  command: 'pptx.chart.setSeries',
  label: '차트 시리즈 설정',
  result,
});
// { id, command, label, status:'ok'|'error', startedAt, finishedAt, durationMs,
//   summary, data, warnings, error?: { code, message } }
```

- `warnings`에는 미지원 보고(`feature:action`)와 실패 코드가 들어간다.
- `status:'error'`면 `error.code`가 있고 `data`에는 `{ error, changedParts }`만 담긴다.
- 워크벤치의 기존 `packages/xlsx/src/browser/command.ts` 타입과 필드가 같아 **import만 교체**하면 된다
  (B 소유 파일이므로 변경은 B가 한다).

---

## 2. B가 바로 쓸 수 있는 새 계약 함수 (38개)

### 2.1 PPTX — 레이아웃·차트 (A301·A302)

| functionId | 입력 | 출력 |
| --- | --- | --- |
| `pptx.layout.inspect` | `{ slideIndex?, includePlaceholders? }` | `{ masters[], layouts[] (type·name·matchingName·placeholders[]), usedBy[], themes[] }` |
| `pptx.chart.inspect` | `{ slideIndex?, shapeId?, ref? }` | `{ charts: [{ slideIndex, shapeId, chartPartName, chartType, title, hasLegend, embeddedWorkbookPart, series[] }] }` |
| `pptx.chart.setSeries` | `{ slideIndex, shapeId?, ref?, seriesIndex, name?, categories?, values?, valueFormat? }` | `{ before, after, embeddedWorkbookStale }` |
| `pptx.chart.setTitle` | `{ slideIndex, shapeId?, ref?, title }` | `{ before, after }` |

- `values`는 number 또는 숫자 문자열. 시리즈 지목은 **배열 위치**(0부터)다.
- 캐시만 바꾸므로 `c:f`/임베디드 워크북은 그대로다. 성공 응답 `meta.unsupported`에
  `chart.embeddedWorkbookSync`가 실린다 — UI에 “워크북 데이터는 별도” 안내를 띄우면 된다.
- `pptx.slide.add`에 `materializePlaceholders?: boolean`, `includeUtilityPlaceholders?: boolean` 추가.
  켜면 레이아웃 placeholder가 슬라이드에 실제 도형으로 생긴다(제목은 `title`로 채움).
- `pptx.slide.duplicate`는 이제 차트·임베디드 워크북을 **분리 복제**한다(기본). 공유가 필요하면
  내부 옵션 `shareCharts: true`(세션 메서드)만 지원하고 계약 함수 입력에는 넣지 않았다.

### 2.2 DOCX — 머리글/바닥글·페이지 레이아웃 (A303)

| functionId | 입력 | 출력 |
| --- | --- | --- |
| `docx.headerFooter.create` | `{ role, type?, section?, text?, paragraphs? }` | `{ partName, role, type, section, relId, created, reused }` |
| `docx.headerFooter.remove` | `{ role, type?, section?, deletePart? }` | `{ removed, partName, relId, section, partDeleted }` |
| `docx.section.setColumns` | `{ sectionIndex?, count?, space?, separator?, widths? }` | `SectionView` |
| `docx.section.setPageNumbering` | `{ sectionIndex?, start?, format? }` | `SectionView` |

- `create`는 파트·관계·`w:sectPr` 참조·콘텐츠 타입을 한 번에 만든다. 같은 역할/타입이 있으면 재사용한다.
- `remove`는 참조만 지우고 파트는 보존한다(`deletePart: true`면 미참조 시에만 삭제).
- `space`·`widths`는 twips.

### 2.3 템플릿·Cross-run (A304)

| functionId | 입력 | 출력 |
| --- | --- | --- |
| `pptx.template.inspect` | `{ slideIndex?, open?, close? }` | `{ tokens: [{ key, count, locations[] }], parts[] }` |
| `pptx.template.fill` | `{ values, slideIndex?, open?, close?, missing? }` | `{ filled[], missing[], partsChanged[] }` |
| `pptx.text.replaceCrossRun` | `{ find, replace, slideIndex?, shapeId?, caseSensitive?, maxReplacements? }` | `{ replacements[], partsChanged[] }` |
| `docx.template.inspect` | `{ partName?, open?, close? }` | `{ tokens[], parts[] }` |
| `docx.template.fill` | `{ values, partName?, open?, close?, missing? }` | `{ filled[], missing[], partsChanged[] }` |
| `docx.text.replaceCrossRun` | `{ find, replace, partName?, caseSensitive?, maxReplacements? }` | `{ replacements[], partsChanged[] }` |

- 기본 토큰은 `{{key}}`(중괄호 안 공백 허용). `open`/`close`로 바꿀 수 있다.
- `missing`: `keep`(기본, 그대로 두고 보고) · `empty`(빈 문자열) · `fail`(`TARGET_NOT_FOUND`, 문서 무변경).
- 치환문은 매치가 시작하는 런에 들어가 **그 런의 서식**을 유지한다.

### 2.4 배치·트랜잭션·히스토리 (A305·A306)

| functionId | 입력 | 출력 |
| --- | --- | --- |
| `pptx.batch.execute` / `docx.batch.execute` | `{ batchId?, operations: [{ operationId, functionId, request, expectedRevision? }], atomicity?, conflictScope? }` | `BatchResult` (`committed`, `results[]`, `changedParts[]`, `skipped?`) |
| `*.transaction.begin` | `{}` | `TransactionStatus` |
| `*.transaction.apply` | `{ transactionId, operationId?, functionId, request, expectedRevision? }` | `{ transactionId, operationId, functionId, result, changedParts, revision }` |
| `*.transaction.commit` | `{ transactionId }` | `TransactionCommitResult` |
| `*.transaction.abort` | `{ transactionId }` | `TransactionCommitResult` |
| `*.transaction.status` | `{ transactionId? }` | `TransactionStatus` 또는 `{ transactions[] }` |
| `*.history.undo` / `redo` | `{}` | `UndoRedoResult` (`revisionBefore/After`, `changedParts`, `history`) |
| `*.history.state` | `{}` | `HistoryState` (`canUndo`, `canRedo`, `undoDepth`, `redoDepth`) |

- `all-or-nothing`: 한 명령이라도 실패하면 전부 복원, `committed:false`, `skipped`에 실행 안 한 ID.
- `best-effort`: 성공한 변경만 남긴다.
- `conflictScope:'object'`는 같은 객체, `'part'`는 같은 파트를 두 명령이 건드리면 `BATCH_CONFLICT`.
- 트랜잭션은 **apply 동안 파트에 반영되지만 Undo 단위는 commit 하나**다. UI에서 “미리보기”처럼 쓰려면
  abort로 되돌리면 된다. 실패한 apply는 이전 스테이징을 유지한다.
- Undo 깊이 100(커밋 단위).

### 2.5 참조 수명주기·Capability (A307·A308)

| functionId | 입력 | 출력 |
| --- | --- | --- |
| `pptx.ref.check` / `docx.ref.check` | `{ ref }` | `ObjectReferenceCheck` (`status`, `found`, `reason?`, `canonicalRef?`, `outdated`, `revision`) |
| `pptx.ref.refresh` / `docx.ref.refresh` | `{ ref }` | 위와 같고 `ref`가 현재 유효 참조로 교체됨 + `changed` |
| `pptx.capability.inventory` / `docx.capability.inventory` | `{}` | `{ contractVersion, format, functions[], capability, unsupported, transaction, batch, undoRedo, references }` |

- `valid` = 같은 주소 같은 객체, `moved` = 객체 생존·주소 변경(`canonicalRef` 저장), `invalidated` = 소멸/모호.
- 참조 지문은 **세션 메모리**다. 저장 후 재개방하면 먼저 `inspect()`/`resolve`로 장부를 채워야 한다.

---

## 3. B 통합 요구사항 (선택 → 권장)

1. **`CommandResult` 교체**: `packages/xlsx/src/browser/command.ts`의 로컬 타입을 계약 타입으로 바꾸고,
   PPTX/DOCX 명령 패널도 `toCommandResult`로 통일하면 A/B 결과 봉투가 같아진다.
2. **탐색기**: `layout`·`master`·`theme`·`chartSeries` 객체가 `inspect()`에 추가됐다. 표시하지 않아도 되지만
   `kind` switch에 default가 필요하다.
3. **차트 패널**: `pptx.chart.inspect` → 시리즈 표(이름/범주/값) 편집 → `setSeries`. 성공 시
   `meta.unsupported`의 `chart.embeddedWorkbookSync`를 경고로 노출해 달라(워크북 데이터는 안 바뀐다).
4. **트랜잭션 UI**: 저장 전 여러 편집을 묶으려면 `transaction.begin → apply… → commit`, 취소는 `abort`.
   Undo/Redo 버튼은 `history.state`의 `canUndo/canRedo`로 활성화하면 된다.
5. **배치**: 다중 선택 편집·일괄 치환은 `batch.execute`(all-or-nothing)로 보내면 부분 적용 사고를 막는다.
6. **템플릿**: `template.inspect`로 토큰 목록을 보여 주고 `template.fill`로 채우면 된다. `missing:'fail'`은
   사용자 확인 후 호출 권장(누락 시 문서 무변경).
7. **레이아웃 placeholder**: 새 슬라이드 UI에서 “레이아웃 상자 포함” 옵션을 켜면 `materializePlaceholders: true`.
8. **워크플로·lockfile·루트 설정**: A는 건드리지 않았다. `npm ci` 그대로 동작한다(신규 의존성 0).

---

## 4. 검증·경계 (A도 같은 규칙)

1. `packages/*/src`는 DOM·Node API 비의존(`tests/core/purity.test.ts`) — 새 core 모듈 포함 위반 0.
2. 입출력은 `Uint8Array`만. 네트워크 호출 0(`tests/core/offline.test.ts`).
3. A 테스트 **395/395**(최종 `beta`, B 43 포함), B E2E **18/18**, SDK 오라클 **6/6 valid**, `qa:ooxml` 긍정 3·부정 1 통과.
4. B 소유 파일 diff 0 — `packages/xlsx apps/workbench apps/desktop docs/engineering-b .github package-lock.json`.
5. 계약 비호환 변경 없음 — 기존 36함수 입력 스키마 불변(`pptx.slide.add` 선택 필드 2개 추가뿐).

---

## 5. 알려진 한계 (B UI에 영향)

1. 차트는 **시리즈 캐시·제목만** — 차트 추가/삭제·축·데이터 레이블·차트 종류 변경은 미지원(보존).
2. 차트 캐시 편집은 임베디드 워크북을 갱신하지 않는다(`chart.embeddedWorkbookSync` 보고).
3. DOCX 머리글/바닥글 필드(PAGE/NUMPAGES) 삽입, first/even 페이지 설정은 미지원.
4. 표 열 삽입/삭제는 두 포맷 모두 미지원(행만).
5. 여러 런 치환은 첫 런 서식만 유지한다.
6. 참조 지문은 세션 메모리 — 재개방 후 한 번 채워야 `moved` 판정이 된다.
7. Undo 깊이 100, 트랜잭션은 단일 세션 전제(CLI는 `tx run` 한 번).
8. 실제 Office 재열기·Tauri WebView·Node/브라우저 해시 동등성은 WO-0004A/0005A.

---

## 6. 인수 체크리스트

- [ ] `npm ci && npm run typecheck && npm test && npm run build` (Node 20/24)
- [ ] `npm run test:e2e` (Chromium)
- [ ] `npm run qa:ooxml`
- [ ] `npx tsx docs/engineering-a/wo-0003/tools/validate-wo-0003.ts`
- [ ] 새 `ObjectKind` 4종에 대한 switch default 처리
- [ ] `CommandResult` 타입 교체(선택)
- [ ] `main` 병합은 PO 승인 후에만
