# WO-0001A — Common Engine & PPTX PoC · ENGINEERING REPORT

**PKPilot0026 — Office Standalone** · Pickle A: Core & Document Engineering
작성 2026-12-11 · 상태 **Gate A1 PASS (A101~A110, B 연동 1항목 이관)** · 계약 `v0.2.1`

| 항목 | 값 |
| --- | --- |
| Baseline (`beta`) | `950abd641edcc64e6802af670deb8056b33abf59` |
| 작업 브랜치 | `feat/wo-0001-a` (baseline에서 분기) |
| **Final SHA (`beta`)** | **`79411313728d51fbe19ff2a07b449c460df2d452`** (PR #6 스쿼시 머지) |
| 병합 대상 | `beta` (PR #6) · `main`은 PO 승인 전 불변 |
| 테스트 | **148/148 PASS** (19 파일 · A0 80 + A1 68) |
| 타입체크 | `typecheck:packages` · `typecheck:node` · `typecheck:apps` · CLI(`apps/cli`) 전부 PASS |
| 워크벤치 빌드 | PASS (`apps/workbench/dist`, 239.46 kB / gzip 75.04 kB) |
| E2E (B 소유 스모크) | **6/6 PASS** (Chromium, 빌드된 Workbench) |
| 브라우저 실행 | **PASS** — Node · Chromium page · Web Worker · B의 정적 Workbench 페이지에서 동일 편집 해시 |
| 교차 런타임 회귀 | A0 해시 그대로(pptx `a1004a5c…`, docx `d52a0fe4…`) — 엔진 재편에도 편집 결과 불변 |

---

## 1. 결과 요약

1. **공용 Document Contract 실행 커널**(`packages/core/src/document.ts`)을 추가했다. 모든 엔진 호출이
   이 커널을 통과하며, 스키마 선검증 · 낙관적 잠금 · 실패 시 스냅샷 복원 · 변경 파트 계산 ·
   콘텐츠 주소 리비전 · No-op 원본 보존이 **한 곳에서** 강제된다(A101).
2. **PPTX 인벤토리**를 슬라이드·도형 단위로 확장했다. 도형 종류(도형/그림/표·차트 프레임/연결선/그룹),
   `p:cNvPr@id`, 위치·크기(EMU와 인치), 회전·flip, placeholder, 문단·런 수, 표 행/열,
   `graphicData@uri`, 그림 관계 id까지 읽는다(A105).
3. **텍스트 찾기/치환**을 계약 함수로 추가했다. 치환은 **런 내부 구간만** 바꾸므로
   `a:rPr`(글꼴·크기·색·굵기)이 그대로 남고, 비대상 파트는 바이트 동일하다. 여러 런에 걸친 매치는
   서식을 보존할 수 없어 `skipped`로 보고한다(A106).
4. **OPC 관계 쓰기**를 구현했다. 관계 추가/삭제는 기존 Relationship 요소의 바이트를 유지하고,
   같은 콘텐츠 타입이면 `[Content_Types].xml`을 다시 쓰지 않는다. 파트 삭제 시 그 파트를 가리키던
   관계를 정리해 댕글링을 만들지 않는다(A102·A103).
5. **무결성 검증**을 강화했다. 댕글링 관계 · 콘텐츠 타입 누락 · XML 비정형 · 관계 Id 중복을 오류로,
   pptxgenjs가 남기는 고아 Override를 경고로 보고한다. 매크로·암호화 컨테이너는 **차단하지 않고 식별**한다(A108).
6. **CLI**(`hd2lab-office`)로 headless 실행 경로를 열었다 — `catalog`·`inspect`·`slides`·`find`·`replace`·`create`.
   Node 의존(`fs`)은 `apps/cli`에만 있고, 문서 연산은 전부 엔진에 위임한다(A110).
7. **브라우저 실행 증거**를 실제 Chromium으로 남겼다. 같은 번들이 Node·페이지·Worker·B의 정적
   Workbench 문서에서 **동일한 export 해시**(`4ca7f5de…`)를 냈고, 번들에 Node 빌트인은 0개다.

---

## 2. Gate A1 판정

| Gate A1 요구 | 판정 | 증거 |
| --- | --- | --- |
| 실제 PPTX 신규 생성 PASS | **PASS** | `packages/pptx/test/create.test.ts`, `packages/pptx/test/export-reopen.test.ts` (표·노트 포함 생성 → 재열기) |
| 기존 PPTX Import PASS | **PASS** | `packages/pptx/test/preservation.test.ts` — 61파트 복합 덱 열기·검증 |
| Slide / Shape 조회 PASS | **PASS** | `packages/pptx/test/inventory.test.ts` — 슬라이드 5, 도형 15(표 1·그림 2·차트 프레임 1), 런 30 |
| 지정 Text 객체 편집 PASS | **PASS** | `preservation.test.ts`(set), `text-replace.test.ts`(find/replace) |
| Export / Reopen PASS | **PASS** | `export-reopen.test.ts` — 재열기 리비전 일치, 재내보내기 동일 바이트 |
| 미대상 객체 유실 0건 | **PASS** | 편집 후 **60/61 파트 바이트 동일**, 추가·삭제 0. 브라우저 4런타임 모두 동일 |
| Browser 실행 PASS | **PASS** | `docs/engineering-a/wo-0001/evidence/browser-gate-a1.json` — Chromium page·Worker·Workbench 페이지 |
| B의 Static Workbench 연동 PASS | **부분 PASS / B 이관** | 엔진 번들을 **B의 빌드된 정적 Workbench 문서 안에서 실행**해 동일 결과 확인(증거 동일 파일의 `workbench`). PPTX UI 배선은 `apps/workbench`(B 소유) 범위라 A가 수정하지 않았다 — `HANDOFF_TO_B.md` §4에 통합 절차를 넘겼다 |

> Gate A1의 마지막 항목만 A 소유 파일로 완결할 수 없다(워크오더 §3.2: `apps/workbench`는 B 소유).
> 엔진이 B의 정적 페이지에서 실제로 도는 것까지는 증명했고, 화면 배선은 B의 다음 통합에서 닫힌다.

---

## 3. Work Package 구현 (A101~A110)

### A101 — Document Contract 구현

| 추가 | 내용 |
| --- | --- |
| `packages/core/src/document.ts` | `DocumentKernel` · `KernelOperation<Req,Res>` · `DocumentBackend` · `digestParts`/`diffPartDigests` · `asOperationError` |
| `packages/core/src/index.ts` | 커널 공개 (DOCX·XLSX 어댑터가 같은 커널을 쓴다) |

커널이 호출마다 강제하는 순서:

```
expectedRevision 검사 → 입력 스키마 검증(+checkRequest) → 파트 스냅샷
  → op.run(request, ctx)                       ← 도메인 로직은 여기만
  → 구조 검증(어댑터 validate)                 ← 실패 시 스냅샷 복원 + INTERNAL
  → 파트 다이제스트 diff → meta.changedParts
  → 리비전 = sha256(내보낸 바이트)
실패: 스냅샷 복원 → 구조화 OperationError (문서 바이트를 싣지 않는다)
```

동기 실행인 이유: 엔진의 입력·상태는 항상 `Uint8Array`와 파트 맵(메모리)이다. 저장소가
비동기(IndexedDB·파일)여도 **열기에서 바이트를 materialize**한 뒤에는 같은 커널이 돈다.
비동기 표면(`DocumentSession.execute`)은 어댑터가 유지한다.

### A102 — OPC Package Open / Save

- `OoxmlPackage.open`은 ZIP·`[Content_Types].xml`·자원 한도를 먼저 검사하고, 열기 검증에서
  댕글링·콘텐츠 타입 누락·XML 비정형을 거부한다.
- `save()`는 `[Content_Types].xml`을 첫 엔트리로 두고 파트명을 정렬하며 고정 mtime·고정 압축
  레벨을 쓴다 → 결정론적 ZIP(재열기·재내보내기 동일 바이트).
- 변경이 없으면 어댑터 `export()`가 **원본 바이트를 그대로** 돌려준다(커널 `exportBytes`).

### A103 — XML · Relationship 처리

| API | 동작 |
| --- | --- |
| `addRelationship(source, {type,target,targetMode,id?})` | 관계 파트가 없으면 만들고 `</Relationships>` 앞에만 삽입, `rIdN` 자동 발급 |
| `removeRelationship(source, id)` | 해당 `<Relationship …/>` 요소만 제거(나머지 바이트 유지) |
| `removeIncomingRelationships(part)` | 파트를 가리키는 관계 정리 |
| `ensureContentType(part, mediaType)` | 이미 같은 타입이면 쓰지 않음 |
| `registerDefault(ext, mediaType)` | 확장자 기본 타입을 없을 때만 등록 |
| `removePart(name)` | 콘텐츠 타입 Override·자기 관계 파트·유입 관계를 함께 정리 |

XML 쓰기는 계속 **외과적**이다: `replaceRunText`는 대상 `a:t` 내부만 바꾸고, 앞뒤 공백이
있을 때만 `xml:space="preserve"`를 붙인다.

### A104 — PPTX Create / Import

- 생성은 `@pkpilot0026/pptx/create`(pptxgenjs 4.0.1)로 분리 유지. 표(`table`)·발표자 노트(`notes`)를
  추가로 만들 수 있다.
- 생성물도 이후에는 같은 `PptxDocument`가 편집한다(생성 라이브러리로 기존 문서를 재구성하지 않는다).
- Import는 `p:sldIdLst` + 관계 그래프로 슬라이드 순서를 푼다(파일명 추측 금지).

### A105 — Slide / Shape Inventory

`packages/opc/src/shapes.ts`(스캐너) + `packages/pptx/src/inventory.ts`(뷰).

- 요소 종류: `p:sp` · `p:pic` · `p:graphicFrame` · `p:cxnSp` · `p:grpSp`
- `a:xfrm`/`p:xfrm`의 `a:off`·`a:ext`(EMU), `rot`(1/60000도), `flipH/flipV`
- `p:ph@type/@idx`(placeholder), `p:cNvPr@id/@name/@descr`
- 문단·런 수와 문단별 텍스트(문단 구분 `\n`)
- `a:tbl` 행/열, `a:graphicData@uri`, `a:blip@r:embed`
- 그룹 중첩 `depth`/`parentShapeId`, 원문 오프셋 `start`/`end`(편집과 같은 원천)

계약 명령 `pptx.slide.inspect`가 같은 뷰를 돌려주므로 Workbench는 TS API 없이도 탐색기를 그릴 수 있다.

### A106 — Text Read / Replace

- `pptx.text.find`: 부분/완전(exact) 일치, 대소문자 구분(기본), 슬라이드·도형 필터, `limit`+정확한 `total`.
- `pptx.text.replace`: 런 내부의 모든 일치를 치환(한 런 다중 일치 지원), `maxReplacements` 제한,
  `caseSensitive`.
- **여러 런에 걸친 매치**는 서식 보존이 불가능하므로 치환하지 않는다. 기본은 `skipped` 보고,
  `crossRun: "fail"`이면 `UNSUPPORTED_FEATURE`로 전체를 거부한다(부분 쓰기 없음).
- 치환 뒤 `meta.changedParts`는 실제 바뀐 파트만. 같은 치환 재실행은 변경 0건(멱등).

### A107 — Export / Reopen

- `meta.revisionAfter` = `sha256:<12hex>:<byteLength>` = 내보낸 바이트의 리비전 = 재열기 리비전.
- 편집 문서 재열기 → 재내보내기가 **동일 바이트**(결정론적 ZIP).
- 생성 문서도 재열기·재내보내기에서 동일 바이트.

### A108 — Package Integrity Validation

- 오류: `DANGLING_RELATIONSHIP`, `MISSING_CONTENT_TYPE`, `MALFORMED_XML`, `DUPLICATE_RELATIONSHIP_ID`.
- 경고: `ORPHAN_CONTENT_TYPE_OVERRIDE`(pptxgenjs 산출물이 남긴다 — 정상 문서를 거부하지 않기 위해 경고).
- 식별: `stats.macroParts`(vbaProject.bin), `stats.encrypted`(EncryptedPackage/EncryptionInfo).
  - 매크로는 `preserved`, 암호화는 `blocked`로 `meta.unsupported`에 실린다.
- 자원 한도: 파트 수·총 바이트·최대 파트 바이트(`ExecutionLimits`), ZIP 엔트리 이름 안전성.
- 편집 실패 시 `export()`는 입력 바이트와 완전히 같다.

### A109 — Fixture / Unit Test

- 신규 테스트 8파일 68건: 커널 9, 도형 스캐너 9, 관계 10, 인벤토리 7, 찾기/치환 14, 무결성 10,
  export/reopen 5, CLI 4.
- 기존 픽스처(`complex-deck.pptx` 61파트)를 그대로 기준선으로 쓰고, 합성 슬라이드 XML로
  placeholder·그룹·연결선·회전·그림·표를 덮었다.
- 픽스처 구성·대상 텍스트는 `fixtures/pptx/README.md`에 고정되어 있고 테스트가 단언한다.

### A110 — Pickle B Workbench 연동 지원

- CLI(headless): `apps/cli/src/index.ts` — `catalog`·`inspect`·`slides`·`find`·`replace`·`create`.
  JSON 출력, 종료 코드 0/64/65/70.
- Workbench용 계약 표면: `pptxEngine.open()` · `session.inspect()` · `session.execute()` · `session.export()`,
  `pptx.slide.inspect`/`pptx.text.*` 명령, `PPTX_CAPABILITY`/`PPTX_FUNCTIONS` 카탈로그.
- 브라우저 번들: Node 빌트인 0개, 869,969 bytes(생성 엔트리 포함·비압축 기준).
- 통합 절차·금지 사항은 [`HANDOFF_TO_B.md`](./HANDOFF_TO_B.md).

---

## 4. 계약 변경 (v0.2.0 → v0.2.1, 전부 추가)

| 변경 | 이유 | 호환성 |
| --- | --- | --- |
| `CONTRACT_VERSION = '0.2.1'` | A1 함수·객체 종류 추가 반영 | 읽기만 하면 호환 |
| `ObjectKind`에 `'table'` 추가 | 표 graphicFrame을 slide/shape/run과 구분해 지목 | 추가만 (기존 switch는 default 필요) |
| `DocumentValidation.stats`에 선택 필드 `duplicateRelationshipIds`·`orphanOverrides`·`macroParts`·`encrypted` | 무결성·위험 요소 보고 | 선택 필드 |

새 계약 함수(모두 `pptx`):

| functionId | 입력 | 출력 | 보존 등급 |
| --- | --- | --- | --- |
| `pptx.slide.inspect` | `{slideIndex?}` | 슬라이드·도형 인벤토리 | `byte-preserving` (읽기) |
| `pptx.text.find` | `{text, exact?, caseSensitive?, slideIndex?, shapeId?, limit?}` | 매치 목록 | `byte-preserving` (읽기) |
| `pptx.text.replace` | `{find, replace, caseSensitive?, slideIndex?, shapeId?, maxReplacements?, crossRun?}` | 치환·건너뜀 목록 | `byte-preserving` |

`pptx.text.set`/`setBatch`/`pptx.presentation.create`는 유지된다(입력 스키마 불변).

---

## 5. 보존·무결성 실측

| 지표 | 목표 | 실측 |
| --- | --- | --- |
| Required command tests | 100% PASS | **148/148** |
| Supported fixture reopen | 100% | 61파트 덱 · 생성 덱 · 편집 덱 전부 재열기 통과 |
| No-op 원본 바이트 보존 | 100% | `export()` == 입력 바이트 (fixture·생성물) |
| 비대상 파트 변경 | 0 | 편집 시 60/61 동일, 추가·삭제 0 |
| 이미지 유실 | 0 | PNG 2 + 썸네일 유지(파트 diff 0) |
| 관계 오류 | 0 | 편집 후 `validate().ok`, 댕글링 0 |
| False success | 0 | 모든 실패 경로에서 `ok:false` + 문서 무변경(테스트 4종) |

---

## 6. Browser / Runtime 동등성

`docs/engineering-a/wo-0001/tools/browser-gate-a1.mjs` (Chromium 160 headless shell, `--no-sandbox`):

| 런타임 | 슬라이드 | 도형 | 표 | no-op 보존 | 변경 파트 | 미변경 | export 해시 | 재열기 해시 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| Node 20.19 (같은 번들) | 5 | 15 | 1 | true | slide3 | 60 | `4ca7f5de4811…` | 동일 |
| Chromium page | 5 | 15 | 1 | true | slide3 | 60 | `4ca7f5de4811…` | 동일 |
| Web Worker (no DOM) | 5 | 15 | 1 | true | slide3 | 60 | `4ca7f5de4811…` | 동일 |
| B 정적 Workbench 페이지 | 5 | 15 | 1 | true | slide3 | 60 | `4ca7f5de4811…` | 동일 |

- 번들: 869,969 bytes(pptxgenjs 포함, 비압축), Node 빌트인 **0개**.
- 브라우저에서 `createPptx`(표 포함)도 실행되어 구조 검증을 통과했다.
- 생성물 바이트 해시는 Node와 브라우저가 다르다(pptxgenjs 내부 메타데이터). **편집 결과**는 4런타임 동일.
- A0 교차 런타임 스크립트(`wo-0000/tools/cross-runtime.mjs`)의 해시가 A0 기록과 같다 → 회귀 없음.

---

## 7. Known Limitations

1. **B Workbench UI 미배선** — `apps/workbench`는 B 소유. 엔진은 B의 정적 페이지에서 실행됨을 확인했으나
   PPTX 탭/탐색기 UI는 B 통합에서 닫힌다(Gate A1 마지막 항목).
2. **여러 런에 걸친 텍스트 치환 미지원** — 서식 보존을 위해 건너뛰고 보고한다. 런 병합은 WO-0002A/0004A.
3. **슬라이드/도형 추가·삭제·이동, 위치·크기 변경, 이미지·표 편집 미지원** — WO-0002A 범위.
4. **차트·SmartArt·애니메이션·OLE는 읽지 않고 보존** — `meta.unsupported`에 보고.
5. **암호화 OOXML은 열지 않는다** — `blocked`로 식별만.
6. **실제 Microsoft PowerPoint 재열기 NOT RUN** — 이 환경에 Office가 없다. Open XML SDK 검증도 A0에서
   별도 PoC로 수행했고, 이번 범위에는 포함하지 않았다(WO-0004A에서 재확인).
7. **Tauri WebView 미검증** — WO-0005A.

---

## 8. 다음 단계 — WO-0002A 준비 상태

이미 있는 것:

- 공용 커널(A101): DOCX 어댑터를 같은 규칙으로 올릴 수 있다.
- 관계·콘텐츠 타입 쓰기(A103): 슬라이드 추가 = 파트 + 관계 + `p:sldIdLst` 항목.
- 도형 스캐너(A105): 위치·크기·텍스트·표·그룹을 이미 읽는다 → A205(위치/크기 제어)는
  `a:xfrm` 속성 쓰기로 확장.
- 계약 함수 카탈로그·스키마·CLI 라우팅.

남은 설계 과제:

- Stable Object Reference: 지금은 `(slideIndex, shapeId)`다. WO-0003A A307 전까지 `shapeId`가
  문서 내 유일하다는 가정을 검증하고, 추가·복제 시 id 발급 규칙을 정해야 한다.
- 슬라이드 추가 시 필요한 관계(`slideLayout`·`notesSlide`)와 `[Content_Types].xml` 등록 순서.
- DOCX 문단/런/표 객체 제어(A202~A203)에 커널 규칙 적용.

---

## 9. 재현 명령

```bash
# 의존성 (Node 20)
npm ci

npm run typecheck                       # packages · node driver · workbench
npx tsc -p apps/cli/tsconfig.json       # CLI (root scripts는 B 소유라 수동 실행)
npm test                                # 148 tests
npm run build                           # workbench
npm run test:e2e                        # B 소유 스모크 6종 (Chromium 설치 필요)

# 브라우저 4런타임 증거 (esbuild + Chromium 필요)
node docs/engineering-a/wo-0001/tools/browser-gate-a1.mjs

# A0 교차 런타임 회귀
node docs/engineering-a/wo-0000/tools/cross-runtime.mjs
```
