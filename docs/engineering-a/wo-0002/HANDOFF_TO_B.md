# HANDOFF TO PICKLE B — WO-0002A (Gate A2)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle A → Pickle B |
| 기준 (`beta`) | `1bf4f749bbbc75fee3dcba9b51d8a7f3d62cb3e7` (WO-0001B Gate B1 통합 후) |
| 작업 브랜치 | `feat/wo-0002-a` (기준 병합 `e2cceec`, 계약 구현 `bd76abb`) |
| **Final SHA (`beta`)** | **`b9d387210887ce842ae4601bf94e7c7683e65c59`** (PR #11 스쿼시 머지) |
| 계약 버전 | **`0.3.0`** (`@pkpilot0026/contracts`) — 0.2.1에서 **추가만** |
| Gate | **A2 PASS** |
| A 소유 변경 | `packages/{contracts,core,opc,pptx,docx}` 일부, `apps/cli`, `tests/core`, `docs/engineering-a`, `fixtures/pptx` |
| B 소유 침범 | **없음** — `packages/xlsx`, `apps/workbench`, `apps/desktop`, `docs/engineering-b`, 루트 설정·lockfile·워크플로 무변경 |

---

## 1. 계약 변경 — 추가만, 기존 호출은 그대로 동작

| 변경 | 내용 | B가 할 일 |
| --- | --- | --- |
| `CONTRACT_VERSION` | `'0.2.1'` → `'0.3.0'` | 버전 문자열 하드코딩 시 갱신 |
| `ObjectKind` | `'section'`·`'headerFooter'`·`'notes'` 추가 | `kind` switch에 default가 없으면 컴파일 오류 → 처리 추가 |
| `ObjectSummary` | `ref?`, `attributes?` | 무시 가능. 탐색기에 표시 권장 |
| `DocumentValidation` | `warnings?` | 무시 가능 |
| `PackageError` (opc) | `object?` 옵션 | 무시 가능 |
| `DocumentBackend` (core) | `afterRestore?()` 훅 | 선택. B의 XLSX 백엔드는 그대로 동작 |
| `OoxmlPackage` (opc) | `refreshContentTypes()`·`reindex()` | 선택(스냅샷 복원 시 인덱스 재해석) |
| `reference.ts` | `formatObjectRef`·`objectRef`·`parseObjectRef`·`sameObjectRef`·`ResolvedObjectReference` | 참조를 저장/복원할 때 사용 |

`DocumentSession`, `OfficeEngine`, `ExecutionResult`, `PartStore`, `XlsxEngineSurface` 시그니처는
**변경 없음**. XLSX 엔진·워크벤치는 코드 수정 없이 빌드·테스트 통과를 확인했다(298 Vitest + 18 E2E).

---

## 2. B가 바로 쓸 수 있는 새 계약 함수 (28개)

### 2.1 PPTX — 슬라이드

| functionId | 입력 | 출력 |
| --- | --- | --- |
| `pptx.slide.add` | `{ position?, layoutPartName?, layoutIndex?, title? }` | `{ slideIndex, partName, slideId, layoutPartName, notesPartName }` |
| `pptx.slide.duplicate` | `{ slideIndex, position? }` | 위와 같음(복제본) |
| `pptx.slide.delete` | `{ slideIndex }` | `{ deletedPartName, removedParts[], retainedMedia[], slidesRemaining }` |
| `pptx.slide.move` | `{ slideIndex, toIndex }` | `{ from, to, order[] }` |

- 위치는 1부터. `add`는 `position` 생략 시 끝, `duplicate`는 원본 바로 뒤.
- 마지막 슬라이드 삭제는 `INVALID_REQUEST`.
- 삭제는 **미디어/차트 파트를 지우지 않는다** — `retainedMedia`로 알려준다(자산 보존 원칙).

### 2.2 PPTX — 도형·표·노트·그림

| functionId | 입력 | 출력 |
| --- | --- | --- |
| `pptx.shape.addTextBox` | `{ slideIndex, x, y, cx, cy, rotation?, text?, paragraphs?, name? }` | `{ slideIndex, partName, shapeId, ref }` |
| `pptx.shape.delete` | `{ slideIndex, shapeId }` 또는 `{ ref }` | `{ …, elementKind, text }` |
| `pptx.shape.setGeometry` | `{ slideIndex?, shapeId?, ref?, x?, y?, cx?, cy?, rotation? }` | `{ …, before, after }` |
| `pptx.shape.setText` | `{ …대상, text? , paragraphs? }` | `{ …, before, after }` |
| `pptx.table.setCellText` | `{ …대상, table?, row, col, text }` | `{ table, row, col, before, after }` |
| `pptx.table.insertRow` | `{ …대상, table?, at?, templateRow? }` | `{ rows }` |
| `pptx.table.deleteRow` | `{ …대상, table?, row }` | `{ rows, deleted }` |
| `pptx.notes.setText` | `{ slideIndex, text? , paragraphs? }` | `{ partName, before, after, created }` |
| `pptx.notes.inspect` | `{ slideIndex? }` | `{ notes: [{ slideIndex, partName, text }] }` |
| `pptx.image.setAltText` | `{ …대상, description }` | `{ …, shapeId, ref }` |
| `pptx.image.replace` | `{ …대상, dataBase64 }` | `{ partName(미디어), bytesBefore, bytesAfter, contentType }` |

- **대상 지정**: `{ slideIndex, shapeId }` 또는 `{ ref }` 중 하나. 둘 다 주면 `INVALID_REQUEST`.
- 좌표는 EMU 정수, 회전은 도(degree). `cx`/`cy`는 0 이상.
- `a:xfrm`이 없으면 엔진이 만든다. 그룹 도형은 `UNSUPPORTED_FEATURE`.
- `pptx.image.replace`는 **같은 포맷 시그니처**만 허용(PNG/JPEG/GIF/WebP/BMP).
- 노트가 없는 슬라이드는 `notes.setText`가 노트 슬라이드를 만든다(`created: true`).
  단, 노트마스터가 없는 덱은 `UNSUPPORTED_FEATURE`.

### 2.3 DOCX — 문단·섹션·표·머리글·그림

| functionId | 입력 | 출력 |
| --- | --- | --- |
| `docx.paragraph.list` | `{ partName?, limit? }` | `{ paragraphs: [{ index, text, style, hasSectionBreak, ref }] }` |
| `docx.paragraph.insert` | `{ text, index?, style? }` | `{ index, partName }` |
| `docx.paragraph.delete` | `{ index }` | `{ index, partName }` |
| `docx.paragraph.setText` | `{ index, text }` | `{ index, before, after }` |
| `docx.section.inspect` | `{ partName? }` | `{ sections: [{ index, pageSize, margins, headerReferences[], footerReferences[], ref }] }` |
| `docx.section.setPage` | `{ sectionIndex?, width?, height?, orientation?, margins? }` | `SectionView` |
| `docx.table.setCellText` | `{ table, row, col, text, partName? }` | `{ table, row, col, before, after }` |
| `docx.table.insertRow` | `{ table, at?, templateRow?, partName? }` | `{ table, rows }` |
| `docx.table.deleteRow` | `{ table, row, partName? }` | `{ table, rows, deleted }` |
| `docx.headerFooter.inspect` | `{}` | `{ entries: [{ partName, role, type, section, relId, paragraphCount, text, ref }] }` |
| `docx.headerFooter.setText` | `{ role, type?, section?, paragraphIndex, runIndex, text, expectedText? }` | `{ partName, before, after }` |
| `docx.image.inspect` | `{}` | `{ images: [{ partName, contentType, bytes, usedBy[], ref }] }` |
| `docx.image.replace` | `{ partName, dataBase64 }` | `{ partName, bytesBefore, bytesAfter }` |

- **문단 인덱스는 본문 직계 `w:p`만** 센다. 표 셀 문단은 `table/row/col`로 지정한다.
- `paragraph.delete`는 섹션 나누기·그림/하이퍼링크/필드/북마크가 있는 문단, 마지막 문단을 거부한다.
- `paragraph.setText`는 첫 런의 `w:rPr`을 유지하며 rich content 문단은 거부한다.
- `section.setPage` 값은 twips(1/20 pt). `orientation`만 주면 크기는 그대로 둔다.
- `headerFooter.setText`는 섹션 참조(`w:headerReference@type`)로 파트를 찾는다.
- 머리글/바닥글 **신규 생성은 미지원**(기존 파트 편집만).

### 2.4 Stable Object Reference

```ts
import { objectRef, parseObjectRef, formatObjectRef } from '@pkpilot0026/contracts';

const inventory = session.inspect();
const entry = inventory.objects.find((o) => o.object.kind === 'shape')!;
entry.ref; // 'pkref1:pptx:shape:ppt/slides/slide2.xml?shapeId=3&slideIndex=2'

await session.execute({ functionId: 'pptx.shape.setGeometry', request: { ref: entry.ref, y: 0 } });
const resolved = (session as PptxDocument).resolveReference(entry.ref!);
// { found, ref, partName, kind, slideIndex, shapeId, text }
```

- 형식: `pkref1:<format>:<kind>:<partName>?<key>=<value>&…` (키 사전순, 값 URI 인코딩).
- 참조는 **문서 주소**다. 저장 후 재개방하면 같은 참조가 같은 객체를 가리키는지 `resolveReference`로 확인하라.
- DOCX 문단 참조는 인덱스 기반이라 문단 삽입/삭제에 밀린다(A307에서 수명주기 확정).

### 2.5 CLI (headless 검증·자동화)

```bash
npx tsx apps/cli/src/index.ts inspect fixtures/docx/complex-report.docx
npx tsx apps/cli/src/index.ts exec fixtures/pptx/complex-deck.pptx pptx.slide.add \
  --request '{"position":2,"title":"추가"}' --out /tmp/out.pptx
npx tsx apps/cli/src/index.ts refs fixtures/pptx/complex-deck.pptx --kind shape
npx tsx apps/cli/src/index.ts resolve fixtures/pptx/complex-deck.pptx 'pkref1:pptx:shape:…'
npx tsx apps/cli/src/index.ts create /tmp/new.docx --format docx --title "새 문서"
```

- `exec`는 계약 함수를 그대로 실행한다(CLI에 문서 로직 없음). `--request`/`--request-file`/`--out`.
- 출력 JSON: `{ ok, functionId, value, changedParts, revision }` 또는 `{ ok:false, error }`.
- 종료 코드 0/64/65/70.

---

## 3. 동작 규칙 — B가 알아야 할 것

1. **`meta.changedParts`는 호출 단위**다(누적 아님). 같은 값을 다시 쓰면 `[]`이고 리비전도 그대로다.
2. **No-op 보존**: 변경이 없으면 `export()`/`save()`가 입력 바이트를 그대로 돌려준다(구조 편집 포함).
3. **`revisionAfter` === 내보낸 바이트의 `sha256:<12hex>:<byteLength>`** (CC-05 유지).
4. **실패는 문서 무변경**: 스키마 위반·대상 없음·범위 밖·포맷 불일치 모두 파트를 한 바이트도 쓰지 않는다.
5. **슬라이드 복제는 미디어/차트를 공유**한다. 차트 편집(A302) 전까지는 “복제 슬라이드의 차트 = 원본과 같은 파트”임을 UI에 표시하라.
6. **슬라이드 추가는 placeholder를 materialize하지 않는다** — 빈 spTree(+선택 제목 상자). 레이아웃 배경은 렌더러가 그린다.
7. **슬라이드 삭제는 미디어/차트를 보존**한다(참조만 해제). 패키지 파트 수가 줄지 않을 수 있다.
8. **DOCX 생성은 결정론적**이다(코어 속성 시각 고정). `createDocx({ createdAt })`로 실제 시각을 줄 수 있다.
9. **DOCX 머리글/바닥글은 기존 파트만** 편집한다. 새 머리글 UI는 만들지 말 것(현재 범위).
10. **표는 행만** 삽입/삭제한다(열은 `table.column` unsupported).

---

## 4. B 통합 요구 (Workbench — B 소유)

우선순위 순:

1. **탐색기 참조 노출**: `inspect().objects[].ref`를 항목별로 저장하고, 편집 명령에 `{ ref }`로 넘기면
   선택 상태가 슬라이드 이동/삭제에 덜 흔들린다. `resolveReference`로 유효성 표시(회색 처리).
2. **PPTX 슬라이드 패널**: `slide.add`/`duplicate`/`delete`/`move` 버튼. 삭제 결과의
   `retainedMedia`를 “자산 보존됨”으로 표시. 마지막 슬라이드 삭제 오류(`INVALID_REQUEST`) 처리.
3. **도형 인스펙터**: `shape.setGeometry`(x/y/cx/cy/rot 입력) + `shape.setText`(문단 편집) +
   `shape.delete`. `PptxShapeView.geometry`는 EMU — 인치 입력 UI는 변환해서 보낼 것.
4. **표 편집**: `table.setCellText`·`insertRow`·`deleteRow`. `PptxShapeView.table`의 rows/cols로 그리드.
5. **노트 편집**: `notes.inspect`로 텍스트를 읽고 `notes.setText`로 저장. `created: true`면 노트 파트가
   새로 생긴 것이므로 패키지 파트 목록을 새로고침.
6. **그림**: `image.setAltText`(접근성)와 `image.replace`(파일 선택 → base64). 같은 포맷만 허용됨을 안내.
7. **DOCX**: 문단 목록/삽입/삭제/교체, 섹션 페이지 설정, 표 셀/행, 머리글/바닥글 편집,
   이미지 조회·교체. `docx.paragraph.list`의 `hasSectionBreak`로 삭제 버튼을 비활성화.
8. **Capability 카드**: `PPTX_CAPABILITY`/`DOCX_CAPABILITY`를 갱신했으니 기능 안내·비활성화 판단에 반영.
9. **오라클(선택)**: `qa:ooxml` 긍정 케이스에 `fixtures/pptx/{complex,base}-deck.pptx`,
   `fixtures/docx/{complex,base}-report.docx`를 추가하면 A 픽스처 회귀가 CI에서 함께 잡힌다.
   (A가 B 스크립트를 수정하지 않았다 — B 판단으로 추가.)

`apps/workbench` 변경은 전부 B 소유다. A는 엔진 표면만 제공했고 워크벤치 코드는 한 줄도 건드리지 않았다.

---

## 5. 검증 상태 (B가 재사용할 증거)

| 항목 | 결과 |
| --- | --- |
| `npm test` | 298/298 PASS (A 신규 88) |
| `npm run typecheck` · `npm run build` | PASS |
| `npm run test:e2e` | 18/18 PASS (B 스모크, Chromium 160) |
| SDK 오라클 | 6/6 valid (픽스처 4 + 편집 산출물 2) |
| `npm run qa:ooxml` (B) | 긍정 3 · 부정 1 PASS (A 변경 후에도 동일) |

NOT RUN: 실제 PowerPoint/Word 재열기(환경에 Office 없음), Tauri WebView(WO-0005A),
Node/브라우저 해시 대조(WO-0005A). 이 항목들은 PASS로 간주하지 않았다.

---

## 6. `HANDOFF_TO_A.md` §4.1 회신 — `base-deck.pptx` `c:axId`

- **결정: 긍정 기준선으로 쓰이므로 정규화한다.**
- 원인: python-pptx 1.0.2가 `c:axId val="-2068027336"` 등 음수 6건 생성.
  SDK는 `MaxInclusive 2147483647`을 적용해 invalid.
- 보정: `c:axId`/`c:crossAx`의 음수를 **절대값**으로 변경(차트 내부 상호 참조라 일관성 유지).
  파트 수 58·텍스트·관계 불변, 차트 XML 속성 6개만 변경.
- 결과: `ooxml-validate 0.0.5` **valid**. `fixtures/docx` 2종도 valid(기존부터).
- 재현: `npx tsx docs/engineering-a/wo-0002/tools/normalize-axid.ts fixtures/pptx/base-deck.pptx`
- 검증: `npx tsx docs/engineering-a/wo-0002/tools/validate-fixtures.ts --edited`
- B 파일(`qa:ooxml`·워크플로)은 수정하지 않았다. `qa:ooxml`에 PPTX/DOCX 픽스처 긍정 케이스를
  넣는 것은 B 판단에 맡긴다(§4-9).

---

## 7. 알려진 한계 (B UI에 영향)

1. 복제 슬라이드의 차트/임베디드 파트 공유(A302 전).
2. 슬라이드 추가 시 레이아웃 placeholder 미materialize.
3. 슬라이드 삭제 후 미사용 미디어/차트 파트 잔존.
4. 표 열 삽입/삭제 미지원(행만).
5. 그룹 도형 좌표 변경 미지원.
6. DOCX 문단 참조 인덱스 기반(A307 전).
7. DOCX 머리글/바닥글 신규 생성 미지원.
8. DOCX rich content 문단 전체 교체 거부.
9. 그림 교체는 같은 포맷만.
10. 여러 런에 걸친 텍스트 치환은 건너뛰고 보고(A1 한계 유지).
11. 렌더 프리뷰 없음 — B2 도입 시 엔진 왕복 결과와 대조 필요.

---

## 8. B 인수 체크리스트

- [ ] `npm ci && npm run typecheck && npm test && npm run build` (Node 20/24)
- [ ] `npm run test:e2e` (Chromium 설치)
- [ ] 워크벤치 빌드에서 `ObjectKind` 신규 값 switch 처리 확인
- [ ] 탐색기 `ref` 노출·해석(선택)
- [ ] 슬라이드/도형/표/노트/DOCX 편집 UI 배선(§4)
- [ ] `base-deck.pptx` 정규화 반영 확인(스키마 valid)
- [ ] `main` 병합은 PO 승인 후에만
