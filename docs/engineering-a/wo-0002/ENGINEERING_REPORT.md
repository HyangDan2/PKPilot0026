# WO-0002A — DOCX / PPTX Object Control · ENGINEERING REPORT

**PKPilot0026 — Office Standalone** · Pickle A: Core & Document Engineering
작성 2026-12-11 · 상태 **Gate A2 PASS** · 계약 `v0.3.0`

| 항목 | 값 |
| --- | --- |
| Baseline (`beta`) | `1bf4f749bbbc75fee3dcba9b51d8a7f3d62cb3e7` (B1 통합 후 — `origin/beta`를 `feat/wo-0002-a`로 병합) |
| 작업 브랜치 | `feat/wo-0002-a` (`1bf4f74` + WO-0002A 구현) |
| **Final SHA (`beta`)** | PR 머지 커밋 — 후속 `docs/wo-0002-a-final-sha` PR에서 기록(WO-0001A와 같은 절차) |
| 병합 대상 | `beta` (PR) · `main`은 PO 승인 전 불변 |
| 테스트 | **298/298 PASS** (29 파일) — WO-0002A 신규 **88건** |
| 타입체크 | `typecheck:packages` · `typecheck:node` · `typecheck:apps` · CLI PASS |
| 워크벤치 빌드 | PASS (`index 398.27 kB / gzip 128.60 kB`) |
| E2E (B 소유 스모크) | **18/18 PASS** (Chromium 160, 병합 후 B 테스트 포함) |
| 스키마 오라클 | **6/6 valid** — 픽스처 4종 + 편집 PPTX/DOCX (ooxml-validate 0.0.5) |

---

## 1. 결과 요약

1. **PPTX 슬라이드 구조 제어**(A204)를 계약 함수로 구현했다 — 추가·복제·삭제·순서 변경.
   `p:sldIdLst` 항목 · `presentation.xml.rels` 관계 · 슬라이드/노트 파트 · `[Content_Types].xml`
   Override를 **한 묶음**으로 만들고 지운다. 슬라이드 순서는 `p:sldIdLst`가 정본이며, 파트 이름은
   비어 있는 번호를 골라 덮어쓰지 않는다.
2. **PPTX 도형·표·노트·그림 제어**(A205·A206)를 구현했다 — 텍스트 상자 추가/삭제,
   `a:xfrm`(위치·크기·회전) 수정, 도형 텍스트 본문 교체, 표 셀 텍스트·행 삽입/삭제,
   발표자 노트 편집(없으면 노트 슬라이드 생성), 그림 대체 텍스트·바이트 교체.
3. **DOCX 핵심 편집**(A201~A203)을 구현했다 — 문단 조회/삽입/삭제/전체 텍스트, 섹션 페이지
   레이아웃(`w:pgSz`·`w:pgMar`), 표 셀·행, 머리글/바닥글(역할·타입·섹션), 그림 조회·교체.
   **DOCX 엔진을 `DocumentKernel`로 이관**해 PPTX와 같은 스키마 선검증·낙관적 잠금·실패 롤백·
   변경 파트 규칙을 쓰게 했다.
4. **Stable Object Reference**(A207)를 도입했다 — 모든 인벤토리 객체가
   `pkref1:<format>:<kind>:<partName>?…` 참조를 갖고, `resolveReference()`가 삭제·이동 뒤의
   상태를 `found`로 보고한다. 슬라이드 이동에도 참조가 흔들리지 않는다(파트 기준).
5. **공용 계약 v0.3.0** — 추가만 했다: `ObjectKind` 3종(`section`·`headerFooter`·`notes`),
   `ObjectSummary.ref`·`attributes`, `DocumentValidation.warnings`, `reference.ts`
   (`formatObjectRef`·`parseObjectRef`·`ResolvedObjectReference`), `DocumentBackend.afterRestore`.
6. **결정론** — DOCX 생성 산출물의 `docProps/core.xml` 시각을 고정값으로 정규화해 같은 입력이
   같은 바이트가 되게 했다(생성 → 재열기 → No-op → 편집 → 재열기 모두 결정론).
7. **픽스처 스키마 정규화** — `base-deck.pptx`의 `c:axId` 음수 6건을 절대값으로 보정해
   Open XML SDK valid를 확보했다(B의 `HANDOFF_TO_A.md` §4.1 처리).
8. **CLI 확장** — `exec`(임의 계약 함수 headless 실행)·`refs`·`resolve`·DOCX `inspect`·
   `create --format docx` 추가. 문서 연산은 여전히 전부 엔진에 위임한다.

---

## 2. Gate A2 판정

| Gate A2 요구 | 판정 | 증거 |
| --- | --- | --- |
| PPTX 핵심 객체 제어 PASS | **PASS** | `packages/pptx/test/structure.test.ts`(12) · `object-control.test.ts`(24) · `tests/core/gate-a2.test.ts` |
| DOCX 핵심 객체 제어 PASS | **PASS** | `packages/docx/test/structure.test.ts`(16) · `object-control.test.ts`(9) · `gate-a2.test.ts` |
| 수정 문서 Export / Reopen PASS | **PASS** | 두 포맷 재열기 `validate().ok`, 재내보내기 동일 바이트, 오라클 valid |
| 이미지 및 테이블 데이터 유실 0건 | **PASS** | 미디어 파트 바이트 비교(교체 대상 외 동일), 표 셀 텍스트 비교, `gate-a2.test.ts` |
| 기존 B0.1 Regression PASS | **PASS** | 60/61 파트 보존·DOCX 단일 파트·생성 경로·No-op 원본 바이트(298/298) |
| 공용 계약 호환성 확인 | **PASS** | 카탈로그↔엔진 바인딩 전수 검사(생성 함수 제외), 동일 실행 봉투·리비전 형식 |

추가 증거:

- `npx tsx docs/engineering-a/wo-0002/tools/validate-fixtures.ts --edited` → **6/6 valid**
  (pptx 2종 + docx 2종 + 슬라이드/도형/표/노트/문단/섹션/머리글을 실제 편집한 산출물 2종).
- B의 Playwright 스모크 18/18 PASS (병합 후 동일 브랜치에서 실행).

---

## 3. Work Package 구현 (A201~A210)

### A201 — DOCX Create / Open / Save

- 생성은 기존 `@pkpilot0026/docx/create`(`docx@9.16.2`) 유지. **편집은 생성 라이브러리로
  재구성하지 않는다**(A0 원칙).
- 생성 직후 `docProps/core.xml`의 `dcterms:created`/`modified`만 고정 시각(기본
  `2026-01-01T00:00:00Z`, `spec.createdAt`으로 변경 가능)으로 바꾸고 `zipParts`로 결정론적으로
  재패키징한다. 같은 spec 두 번 생성 → **동일 바이트**(테스트).
- `DocxDocument`를 `DocumentKernel` 기반으로 이관. 기존 `docx.text.set`의 동작·오류 코드·
  `meta.changedParts`(호출 단위 diff)는 그대로 유지된다.

### A202 — Paragraph / Run / Section 제어

| 함수 | 동작 | 보존 규칙 |
| --- | --- | --- |
| `docx.paragraph.list` | 본문 직계 `w:p` 목록(텍스트·스타일·섹션 나누기·ref) | 읽기 |
| `docx.paragraph.insert` | 지정 인덱스 앞/끝에 문단 삽입, `w:pStyle` 선택 | 대상 파트만 |
| `docx.paragraph.delete` | 문단 제거 | 섹션 나누기·그림/하이퍼링크/필드/북마크 문단·마지막 문단 거부 |
| `docx.paragraph.setText` | 문단 전체 텍스트 교체 | 첫 런 `w:rPr` 유지, rich content 문단 거부 |
| `docx.section.inspect` | `w:sectPr` 목록(크기·방향·여백·머리글/바닥글 참조) | 읽기 |
| `docx.section.setPage` | 섹션 `w:pgSz`·`w:pgMar` 수정(있으면 속성만, 없으면 스키마 순서 자리에 생성) | 대상 파트만 |

문단 인덱스는 **본문 직계 `w:p`만** 센다(표 셀 문단은 `table/row/col` 주소). 스타일 id는
`^[A-Za-z_][\w.-]{0,63}$`만 허용한다.

### A203 — Table / Image 제어

- `docx.table.setCellText` — 셀 첫 문단의 첫 런 서식을 유지하고 나머지 런 텍스트를 비운다.
- `docx.table.insertRow`/`deleteRow` — 템플릿 행 구조를 복제하고 `w:t`만 비운다.
  `w:tblHeader`·`w:cantSplit`은 복제본에서 제거. 최소 1행 유지.
- `docx.image.inspect` — 관계 그래프의 이미지 파트·콘텐츠 타입·사용처.
- `docx.image.replace` — 같은 포맷(PNG/JPEG/GIF/WebP/BMP 시그니처 검사)일 때만 미디어 파트
  바이트를 교체. 표·본문·관계는 그대로.
- 열 삽입/삭제는 범위 밖(`table.column` unsupported로 보고).

### A204 — PPTX Slide 추가 / 삭제 / 복제 (+ 순서)

| 함수 | 패키징 |
| --- | --- |
| `pptx.slide.add` | 새 슬라이드 파트 + 관계 파트(레이아웃) + `presentation.xml.rels` + `p:sldIdLst` 항목 + Override. 제목을 주면 텍스트 상자 1개 |
| `pptx.slide.duplicate` | 슬라이드 XML·관계 복제, 노트 파트도 복제(노트마스터·역참조 관계), 미디어/차트는 **공유** |
| `pptx.slide.delete` | `p:sldIdLst` 항목·프레젠테이션 관계·슬라이드·관계·노트 제거. 미디어/차트 파트는 **보존**(참조 해제만) |
| `pptx.slide.move` | `p:sldIdLst` 자식 순서만 재배열(요소 원문 재사용, 파트 이름·sldId 값 불변) |

- 레이아웃은 `layoutPartName`/`layoutIndex`/삽입 위치의 이웃 슬라이드 순으로 결정한다.
- 마지막 슬라이드는 삭제할 수 없다(`INVALID_REQUEST`, 문서 무변경).
- 삭제 후 미디어가 참조되지 않아도 파트를 지우지 않는다 — “미지원 객체·자산 무단 삭제 금지”.

### A205 — Shape Position / Size

- `pptx.shape.addTextBox` — `p:spTree`에 텍스트 상자 추가, `p:cNvPr@id`는 현재 최대+1.
- `pptx.shape.setGeometry` — `a:off@x,y` · `a:ext@cx,cy` · `a:xfrm@rot`(1/60000도) 수정.
  `a:xfrm`이 없으면 `p:spPr`(graphicFrame은 `p:graphic` 앞)에 생성. 회전 0은 `rot` 제거.
- 그룹(`p:grpSp`)은 좌표계가 달라 거부한다(`UNSUPPORTED_FEATURE`).
- 같은 값을 다시 쓰면 XML이 바뀌지 않아 `changedParts: []`·리비전 불변(멱등).

### A206 — Text / Image / Table 편집

- `pptx.shape.setText` — `p:txBody`의 `a:bodyPr`(자동 맞춤·여백)를 유지하고 문단만 교체.
  `p:txBody`가 없으면 `p:spPr` 뒤에 생성. 그림·표·차트 프레임은 거부.
- `pptx.shape.delete` — 요소 범위만 제거(같은 슬라이드 다른 도형 바이트 보존).
- `pptx.table.setCellText` — 셀 첫 런 서식 유지, 나머지 런 비움. 런이 없으면 첫 문단에 생성.
- `pptx.table.insertRow`/`deleteRow` — 템플릿 행 복제(`a:t` 비움, `a:tblHeader` 제거), 최소 1행.
- `pptx.notes.setText` — 본문 placeholder(`p:ph type="body"`) 텍스트 편집. 노트 파트가 없으면
  노트 슬라이드를 만들어 슬라이드 관계·Override·노트마스터 관계를 붙인다(노트마스터 없으면 거부).
- `pptx.notes.inspect` — 슬라이드별 노트 파트·텍스트.
- `pptx.image.setAltText` — `p:cNvPr@descr`만 수정.
- `pptx.image.replace` — `a:blip@r:embed` 관계의 미디어 파트 바이트 교체(같은 포맷 시그니처 검사).

### A207 — Object Inventory 확장 + Stable Object Reference

- `inspect()` 객체 종류: `slide`·`shape`·`image`·`table`·`run`·`notes`(pptx),
  `paragraph`·`run`·`tableCell`·`table`·`section`·`headerFooter`·`image`(docx).
- 모든 객체에 `ref`(`pkref1:…`)와 포맷별 `attributes`(도형 종류·좌표·표 크기·스타일 등).
- 참조 형식: `pkref1:<format>:<kind>:<partName>?<locator key>=<value>&…` — 로케이터 키 사전순,
  값 URI 인코딩. `formatObjectRef`/`parseObjectRef`는 순수 함수(계약 패키지).
- `PptxDocument.resolveReference` / `DocxDocument.resolveReference` → `ResolvedObjectReference`
  (`found`·`slideIndex`·`text`). 삭제된 객체·없는 파트는 `found:false`.
- **한계(의도적)**: DOCX 문단 참조는 `paragraphIndex` 기반이라 문단 삽입/삭제로 밀린다.
  WO-0003A A307에서 참조 수명주기(재해석·갱신)를 확정한다. PPTX 참조는 `partName`+`shapeId`
  기준이라 슬라이드 순서 변경에 흔들리지 않는다.

### A208 — Format별 Fixture 및 오류 검증

- `fixtures/pptx/base-deck.pptx` 정규화(§6) + `fixtures/pptx/replacement.png` 추가.
- 스키마 오라클 도구(`validate-fixtures.ts`)와 정규화 도구(`normalize-axid.ts`)를
  `docs/engineering-a/wo-0002/tools/`에 추가.
- 오류 계약 전수 테스트: 없는 대상·범위 밖·모호한 대상·스키마 위반·포맷 불일치·마지막 행/슬라이드·
  rich content 거부 → 모두 `ok:false` + 패키지 무변경(`gate-a2.test.ts`).

### A209 — CLI 확장 (A110 연장)

`hd2lab-office`:

```
catalog | inspect <file> | slides <file.pptx> | find | replace
exec <file> <functionId> [--request JSON|--request-file] [--out]
refs <file> [--kind] | resolve <file> <ref>
create <out> [--format pptx|docx] [--title]
```

- `exec`는 계약 함수 하나를 headless로 실행하는 **유일한 구조 편집 경로**다(CLI에 문서 로직 없음).
- PPTX/DOCX 자동 판별은 OPC 메인 파트 관계로 한다.
- JSON 출력·종료 코드 0/64/65/70 유지.

### A210 — 문서·인수인계

- 본 문서 + `QA_REPORT.md` + `HANDOFF_TO_B.md`.
- 계약 v0.3.0 변경표와 B 통합 요구사항을 핸드오프에 명시.

---

## 4. 계약 변경 (v0.2.1 → v0.3.0, 전부 추가)

| 변경 | 내용 | 호환성 |
| --- | --- | --- |
| `ObjectKind` | `'section'`·`'headerFooter'`·`'notes'` 추가 | 추가만 — exhaustive switch는 default 필요 |
| `ObjectSummary` | `ref?`, `attributes?` 추가 | 선택 필드 |
| `DocumentValidation` | `warnings?` 추가 | 선택 필드 |
| `reference.ts` | `OBJECT_REF_PREFIX`, `ObjectReferenceParts`, `ResolvedObjectReference`, `formatObjectRef`, `objectRef`, `parseObjectRef`, `sameObjectRef` | 신규 모듈 |
| `DocumentBackend` (core) | `afterRestore?()` 훅 추가 | 선택 — 기존 백엔드 그대로 동작 |
| `OoxmlPackage` (opc) | `refreshContentTypes()`·`reindex()` 추가 | 추가 |
| `PackageError` (opc) | `object?` 옵션 추가 | 추가 |

새 계약 함수(28개):

| 포맷 | functionId |
| --- | --- |
| PPTX | `slide.add` · `slide.duplicate` · `slide.delete` · `slide.move` · `shape.addTextBox` · `shape.delete` · `shape.setGeometry` · `shape.setText` · `table.setCellText` · `table.insertRow` · `table.deleteRow` · `notes.setText` · `notes.inspect` · `image.setAltText` · `image.replace` |
| DOCX | `paragraph.list` · `paragraph.insert` · `paragraph.delete` · `paragraph.setText` · `section.inspect` · `section.setPage` · `table.setCellText` · `table.insertRow` · `table.deleteRow` · `headerFooter.inspect` · `headerFooter.setText` · `image.inspect` · `image.replace` |

기존 함수(`pptx.text.*`, `pptx.slide.inspect`, `pptx.presentation.create`, `docx.text.set`,
`docx.document.create`)의 입력 스키마는 변하지 않았다.

---

## 5. 보존·무결성 실측

| 지표 | 목표 | 실측 |
| --- | --- | --- |
| Required command tests | 100% PASS | **298/298** (WO-0002A 신규 88) |
| Supported fixture reopen | 100% | 편집 PPTX/DOCX 재열기·재내보내기 동일 바이트 |
| No-op 원본 바이트 보존 | 100% | `export()` == 입력 (두 포맷, 생성물 포함) |
| 비대상 파트 변경 | 0 | PPTX 런 편집 60/61 동일, 구조 편집은 기대 파트만, DOCX 대상 파트만 |
| 이미지 유실 | 0 | 복합 덱 PNG 2·DOCX PNG 1 바이트 비교 |
| 표 데이터 유실 | 0 | 편집 셀 외 텍스트·서식(헤더 셀 음영·굵기) 유지 |
| 관계 오류 | 0 | 모든 구조 편집 후 `validate().ok`, 댁글링 0 |
| 스키마 위반 | 0 | SDK 오라클 6/6 valid |
| False success | 0 | 실패 8경로 `ok:false` + 매니페스트 동일 |

구조 편집 후 파트 diff(테스트 단언):

- 슬라이드 추가: `added = [slideN.xml, _rels/slideN.xml.rels]`, `changed = [presentation.xml, presentation.xml.rels, Content_Types]`, 기존 슬라이드 XML 변경 0.
- 슬라이드 복제(노트 포함): `added = 4`(슬라이드·관계·노트·노트 관계), 원본 슬라이드 파트 변경 0, 미디어 파트 수 불변.
- 슬라이드 삭제: `removed = 4`(슬라이드·관계·노트·노트 관계), 나머지 슬라이드 파트 변경 0, 미디어 보존.
- 순서 변경: `changed = [ppt/presentation.xml]`만, `sldId` 값 집합 불변.
- 표 셀/행: 대상 슬라이드 파트만, 다른 셀 텍스트·`a:defRPr` 유지.
- DOCX 문단/섹션/표/머리글: `word/document.xml` 또는 해당 머리글 파트만, `styles.xml`·`numbering.xml`·`footnotes.xml`·`theme` 변경 0.

---

## 6. `base-deck.pptx` 스키마 정규화 (B 요청 §4.1)

- 문제: python-pptx 1.0.2 산출물 `ppt/charts/chart1.xml`의 `c:axId val="-2068027336"` 등 6건이
  `UInt32`/SDK `MaxInclusive 2147483647` 위반 → ooxml-validate invalid 6.
- 결정: **긍정 기준선으로 쓰이므로 정규화한다.** axis id는 차트 내부 상호 참조 식별자이므로
  부호만 제거한 절대값(`2226939960`·`2180972856` 계열)으로 바꾸면 `c:axId`/`c:crossAx`
  참조가 유지된다. 파트 수(58)·텍스트·관계는 불변, 차트 XML 속성 6개만 변경.
- 결과: `ooxml-validate` **valid** (base-deck·complex-deck·docx 2종 모두).
- 도구: `docs/engineering-a/wo-0002/tools/normalize-axid.ts`(재현 가능) ·
  `docs/engineering-a/wo-0002/tools/validate-fixtures.ts [--edited]`.
- 문서: `fixtures/pptx/README.md`에 원인·보정 규칙·검증 명령 기록.
- B의 `qa:ooxml`은 XLSX 전용 긍정/부정 통제이므로 **수정하지 않았다**(B 소유·경계 존중).
  B가 원하면 같은 4종을 `qa:ooxml` 긍정 케이스에 추가할 수 있다(HANDOFF 참조).

---

## 7. 알려진 한계 (Known Limitations)

1. **실제 Microsoft PowerPoint/Word 재열기 NOT RUN** — 이 환경에 Office가 없다. 대신 Open XML SDK
   스키마 오라클로 편집 산출물 2종을 검증했다(6/6 valid). 실기 재열기는 WO-0004A/PO UAT에서 닫는다.
2. **추가·복제 슬라이드는 차트/임베디드 파트를 공유**한다. 차트 데이터 편집이 들어오면 두 슬라이드에
   동시에 반영된다 — A302(차트 제어)에서 파트 복제·참조 재작성으로 해소한다.
3. **슬라이드 추가는 레이아웃 placeholder를 materialize하지 않는다** — 빈 `p:spTree`(+선택 제목 상자)로
   만들고 레이아웃 관계만 건다. PowerPoint는 레이아웃 배경을 표시하지만 placeholder 편집은 사용자가
   새로 넣어야 한다(`slide.layoutPlaceholderMaterialization`으로 보고).
4. **표 행만 지원** — 열 삽입/삭제는 범위 밖(`table.column`). DOCX 열도 동일.
5. **그룹 도형 좌표 변경 거부** — 자식 좌표계(`chOff`/`chExt`) 변환은 A305/0003A로.
6. **DOCX 문단 참조는 인덱스 기반** — 삽입/삭제로 밀린다(A307에서 수명주기 확정).
7. **DOCX 머리글/바닥글은 편집만** — 새 머리글 파트 생성·섹션 참조 추가는 미지원.
8. **DOCX 문단 전체 교체는 rich content 문단 거부** — 하이퍼링크·그림·필드·북마크가 있는 문단은
   런 단위 편집(`docx.text.set`)만 쓴다.
9. **슬라이드 삭제는 미디어/차트를 지우지 않는다** — 참조만 해제되어 패키지에 남는다(자산 보존 우선).
   필요하면 A402/A404의 “미사용 파트 정리” 정책으로 다룬다.
10. **그림 교체는 같은 포맷만** — PNG↔JPEG 변환은 콘텐츠 타입·확장자 재작성이 필요해 거부.
11. **여러 런에 걸친 텍스트 치환은 여전히 건너뛴다**(A1 한계 유지).
12. **Tauri WebView·Node/브라우저 실행 동등성** — WO-0005A. 이번 브라우저 증거는 B의 Playwright
    18건(엔진 연동 포함)으로 갈음했다.
13. **XLSX는 범위 밖** — B 소유. 공용 계약(PartStore·ExecutionResult·ObjectKind)은 그대로 재사용된다.
14. **렌더 프리뷰 없음** — 엔진 왕복만 검증. B2의 `pptx-preview`/`docx-preview` 도입 시 대조 QA 필요.

---

## 8. 다음 단계 — WO-0003A 준비 상태

이미 있는 것:

- `DocumentKernel` 위에 PPTX·DOCX 모든 함수가 올라가 있다 → 트랜잭션(A306)은 커널 스테이징/커밋으로 확장.
- 슬라이드·도형·표·노트·그림의 파트 단위 쓰기 경로와 관계/콘텐츠 타입 정합성 규칙.
- Stable Reference 발급·해석 기반(A207) → A307에서 재해석·갱신·무효화 정책.
- 스키마 오라클 도구·정규화 픽스처·298 테스트 회귀.

설계 과제:

- A301 마스터/레이아웃/테마 보존 검증: 추가 슬라이드의 placeholder materialize 정책.
- A302 차트 시리즈 제어: 복제 슬라이드의 차트 파트 분리(공유 해소) 규칙.
- A305 배치: 이미 `pptx.text.setBatch`가 있으나 원자성은 커널 스냅샷 1회로 충분한지 확인.
- A306 Transaction: `apply`(스테이징)와 `commit`/`abort`를 `ExecutionResult`로 노출.

---

## 9. 재현 명령

```bash
# 의존성 (Node 20.19+)
npm ci

npm run typecheck                       # packages · node driver · workbench
npx tsc -p apps/cli/tsconfig.json       # CLI
npm test                                # 298 tests
npm run build                           # workbench
npx playwright install --with-deps chromium && npm run test:e2e   # 18 E2E

# 스키마 오라클 (Open XML SDK 0.0.5, 최초 1회 ~40MB 다운로드)
npx tsx docs/engineering-a/wo-0002/tools/validate-fixtures.ts --edited

# base-deck 재정규화(필요 시)
npx tsx docs/engineering-a/wo-0002/tools/normalize-axid.ts fixtures/pptx/base-deck.pptx

# B 오라클(XLSX)
npm run qa:ooxml
```
