# WO-0000A — Foundation & OSS Selection · ENGINEERING REPORT

**PKPilot0026 — Office Standalone** · Pickle A: Core & Document Engineering
작성 2026-12-11 · 상태 **Gate A0 PASS (A001~A008)** · 계약 `v0.2.0`

| 항목 | 값 |
| --- | --- |
| Baseline (beta) | `136361f47be205cd967fb16ec0f417e82054f394` |
| 작업 브랜치 | `feat/wo-0000-a` (baseline에서 분기) |
| 병합 대상 | `beta` (PR) · `main`은 PO 승인 전 불변 |
| 테스트 | **80/80 PASS** (A 신규 55 + B 기존 25) |
| 타입체크 | `typecheck:packages` · `typecheck:node` · `typecheck:apps` 전부 PASS |
| 워크벤치 빌드 | PASS (`apps/workbench/dist`) |
| 실측 근거 | 선행 PoC `/workspace/pkpilot0026-oss-poc/` (A001~A007). 이 저장소에는 결론과 재현 테스트만 들어왔다 |

---

## 1. 결과 요약

1. **`packages/contracts` v0.2.0** — WO-0000A가 요구한 12개 계약 영역을 전부 타입으로 고정하고,
   `PartStore`·`XlsxEngineSurface`·`OfficeEngine`까지 공용 경계로 확정했다. PoC 초안의 불일치
   (`part` vs `partName`, 발급 주체가 모호한 `documentId`)를 정리했다.
2. **`packages/opc`** — OPC(ZIP·관계·콘텐츠 타입) 계층을 정식 구현. `fflate 0.8.4` +
   `fast-xml-parser 5.12.1`만 쓴다. 파트 페이로드는 절대 재직렬화하지 않는다.
3. **`packages/core`** — 리비전(콘텐츠 주소)·실행 봉투·JSON Schema 검증기·자원 한도·파트 이름
   안전성. Node/DOM 빌트인 0개.
4. **`packages/pptx` · `packages/docx`** — 열기 → 주소 지정 → 편집 → 내보내기까지 동작.
   `PptxDocument`/`DocxDocument`가 계약 `DocumentSession`을 구현하고, `pptxEngine`/`docxEngine`이
   `OfficeEngine`을 바인딩한다.
5. **생성 경로 분리** — `pptxgenjs@4.0.1`/`docx@9.16.2`는 `@pkpilot0026/pptx/create`,
   `@pkpilot0026/docx/create` 별도 엔트리로만 들어간다. 편집 번들에 생성 라이브러리가 섞이지 않는다.
6. **교차 런타임 동등성** — 같은 편집을 Node · Chromium 페이지 · Web Worker에서 실행해
   export SHA-256이 **완전 일치**했다(§6).

---

## 2. Gate A0 판정

| Gate A0 요구 | 판정 | 증거 |
| --- | --- | --- |
| OSS 실제 실행 검증 PASS | **PASS** | 실제 라이브러리로 생성·편집·재열기: `packages/{pptx,docx}/test/create.test.ts`, `packages/opc/test/package.test.ts` |
| License 검토 완료 | **PASS** | §3. 4개 채택 OSS 전부 MIT, 카피레프트 0건, 전이 의존 44개 실측(PoC) |
| 최소 Common Function Contract 확정 | **PASS** | `packages/contracts` v0.2.0, 12개 영역 매핑 §4 |
| 기존 PPTX 수정 PoC PASS | **PASS** | 61파트 중 1개만 변경·**60파트 바이트 동일**, 재열기·구조검증 통과 |
| DOCX 편집 방식 검증 완료 | **PASS** | 23파트 중 1개만 변경·**22파트 바이트 동일** |
| Browser / Node 호환 가능성 확인 | **PASS** | §6 Node=Page=Worker 동일 해시, 번들 Node 빌트인 0 |
| B에 Contract 및 SHA 전달 | **PASS** | [`HANDOFF_TO_B.md`](./HANDOFF_TO_B.md) |

**Gate A0 PASS → WO-0001A 진입 가능.** (WO-0001A 착수는 B의 beta 병합 후 최신 SHA 기준)

---

## 3. 채택 OSS (A001 · A007)

| 패키지 | 버전 | 라이선스 | 의존성 | 배치 | 판정 |
| --- | --- | --- | --- | --- | --- |
| `fflate` | 0.8.4 | MIT | 0 | `packages/opc` | **ZIP 코어.** 결정론적 재패키징·의존성 0·브라우저 안전 |
| `fast-xml-parser` | 5.12.1 | MIT | 6 | `packages/opc` | **검증/조회 전용.** 쓰기(직렬화)에는 쓰지 않는다 |
| `pptxgenjs` | 4.0.1 | MIT | 4 (+`https` 스텁) | `packages/pptx/src/create` | **신규 생성 전용.** 기존 문서 편집 금지 |
| `docx` | 9.16.2 | MIT | 3 | `packages/docx/src/create` | **신규 생성 전용.** 기존 문서 편집 금지 |
| `ooxml-validate` | 0.0.5 | MIT | 0 | (워크스페이스 의존성 아님) | **CI 스키마 오라클.** B가 야간 잡에 넣는다(§10) |

- 전이 의존 44개 실측: MIT 35, Apache-2.0 4, BSD-3-Clause 1, ISC 2, `(MIT OR GPL-3.0-or-later)` 1(jszip),
  `(MIT AND Zlib)` 1(pako). **상업 배포에 걸리는 카피레프트 0건.**
- `jszip`은 채택하지 않았다(fflate가 더 가볍고 의존성 0). 필요해질 경우 `NOTICE`에 "jszip: MIT elected"를 적는다.
- **`ooxml-validate`를 의존성으로 넣지 않은 이유**: .NET 바이너리(약 110MB) + Node `>=24` 요구.
  저장소 CI는 Node 20/24 매트릭스이고 워크플로는 B 소유이므로, B가 Node 24 라인에 야간 잡으로 붙이는 것이 맞다.
  대신 PoC에서 원본·편집본 모두 **schema-valid(0 errors)**, 음성 통제(필수 요소 제거) 실패를 확인했다.

### 3.1 생성 라이브러리를 편집에 쓰지 않는 이유 (실측)

| 지표 | PPTX (원본 → pptxgenjs 재생성) | DOCX (원본 → docx 재생성) |
| --- | --- | --- |
| 파트 수 | 61 → **36** (31개 파트명 소실) | 23 → **17** (9개 소실) |
| 표 | 1 → **0** | 1 → **0** |
| 차트 / 그림 | 1 → **0** / 2 → **0** | – / 1 → **0** |
| 노트 | 텍스트 있는 노트 2 → **0** | – |
| 헤더·섹션 | – | 2 → 1, 헤더 2 → 0 |
| 스키마 | **invalid, 3 errors** (차트 `c:axId` 위치 등) | valid |

즉 재생성 경로는 "원본 보존" 요구를 구조적으로 만족할 수 없다. **편집은 OPC 파트 치환**이어야 한다.

---

## 4. Common Function Contract v0.2.0 (A002)

`packages/contracts/src/{format,schema,errors,capability,identity,part-store,result,engine,registry,xlsx}.ts`

| WO-0000A 요구 12영역 | 계약 표면 |
| --- | --- |
| 1. Function Identity | `FunctionIdentity` (`functionId` `<format>.<object>.<verb>`, `version`, `namespace`, `displayName{en,ko}`) |
| 2. Function Description | `FunctionDescription` (summary/description/**limitations**/examples) |
| 3. Input Schema | `InputSchema` (`strict`, `schemaId`, `maxPayloadBytes`) + `JsonSchema` |
| 4. Output Schema | `OutputSchema` (`returnsDocument`) |
| 5. Error Contract | `COMMON_ERROR_CODES` 11종 — 각 코드에 `recoverable`·`documentUnchanged` 명시, `ERROR_INVARIANTS` |
| 6. Capability | `Capability`(supports/preserves/preservation/idempotent/requiresFullParse/**creates**) + `UnsupportedHandling` |
| 7. Document Identity | `DocumentIdentity` — `documentId`는 **호출자 발급·영속**, 엔진은 `contentHash` 검증만 |
| 8. Object Identity | `ObjectIdentity` — `partName` + `kind`(run/paragraph/tableCell/shape/slide/chart/image/sheet) + `locator` + 선택 `objectId` |
| 9. Document Revision | `DocumentRevision` — `sha256:<12hex>:<byteLength>`, `parentRevision` |
| 10. Execution Result | `ExecutionResult` + `ExecutionMeta`(`changedParts`·`unsupported`·revision before/after) |
| 11. Unsupported Feature Handling | `UnsupportedFeatureReport`(preserved/ignored/blocked) + `UnsupportedPolicy`(기본 `preserve-and-report`) |
| 12. 공용 재사용 경계 | `PartStore`, `XlsxEngineSurface`(B), `OfficeEngine`/`DocumentSession`(어댑터) |

### 4.1 v0.2 정리 내역 (PoC 초안 → 확정)

| 항목 | 초안(PoC) | v0.2 확정 |
| --- | --- | --- |
| 파트 표기 | `part`(값 객체) / `partName`(계약) 혼재 | **`partName` 단일 표기** — 계약·구현·테스트 동일 |
| `documentId` 발급 | 모호(엔진 생성 여부 미정) | **호출자 발급·영속**, 엔진은 `contentHash`로 검증. 미지정 시 콘텐츠 해시 유도값(`doc:<format>:<12hex>:<len>`) |
| `changedParts` | 열 때부터의 누적 diff | **그 호출이** 바꾼 파트(멱등 호출은 `[]`) |
| 취소 신호 | `AbortSignal`(DOM 타입 의존) | `CancellationSignal`(구조적 최소 타입) — `lib: ES2022`에서 컴파일, 실제 `AbortSignal` 그대로 대입 가능 |
| Capability | 생성/편집 구분 없음 | `Capability.creates` + 생성 엔트리 분리 |
| 오류 코드 | 10종 | **11종**(`INVALID_REQUEST` 추가 — 스키마 위반을 `UNSUPPORTED_VALUE`와 구분) |

### 4.2 계약 적합성 검사

`CONFORMANCE_CHECKS` CC-01~CC-08을 선언하고, 각 항목을 실제 테스트에 매핑했다(`tests/core/contract.test.ts`,
`packages/{pptx,docx}/test/preservation.test.ts`). 특히:

- **CC-03**: `meta.changedParts` 밖 파트가 바이트 동일 (PPTX 60/61, DOCX 22/23)
- **CC-05**: `revisionAfter` = 내보낸 바이트 SHA-256
- **CC-06**: 실패 시 export 바이트 = 입력 바이트(부분 쓰기 0)
- **CC-07**: 배치 실패 시 파트 매니페스트 무변경

---

## 5. 구현 (A003~A006)

### 5.1 패키지 구성

| 패키지 | 공개 표면 | 핵심 파일 |
| --- | --- | --- |
| `contracts` | 12영역 타입 + `CONTRACT_VERSION` + `CONFORMANCE_CHECKS` | `src/*.ts` (타입·상수만) |
| `core` | `identityFor`·`revisionOf`·`parseRevision`·`verifyDocumentIdentity`·`sha256Hex`·`operationError`·`metaFor`·`validateSchema`·`checkPackageLimits`·`isSafePartName`·`detectRuntime` | `sha256`, `revision`, `result`, `schema-validator`, `limits`, `runtime` |
| `opc` | `OoxmlPackage`·`PackagePartStore`·`zipParts`/`unzipMap`·`scanPptxRuns`/`scanDocxRuns`·`replaceRunText`·`validatePackage`·`diffManifests`·`PackageError` | `zip`, `xml`, `content-types`, `relationships`, `package`, `part-store` |
| `pptx` | `PptxDocument`, `pptxEngine`, `PPTX_CAPABILITY`, `PPTX_FUNCTIONS` | `document`, `engine`, `schemas` |
| `pptx/create` | `createPptx` | `create/index` |
| `docx` | `DocxDocument`, `docxEngine`, `DOCX_CAPABILITY`, `DOCX_FUNCTIONS` | `document`, `engine`, `schemas` |
| `docx/create` | `createDocx` | `create/index` |

### 5.2 편집 파이프라인 (PPTX·DOCX 공통)

1. `OoxmlPackage.open(bytes)` — ZIP 읽기, 엔트리 이름 검증, 자원 한도, (기본) 구조 검증
2. `PackagePartStore` — 파트 저장소 + 열 때의 매니페스트 기준선
3. 대상 파트에서 `<a:t>`/`<w:t>` 런을 **오프셋과 함께** 스캔 (도형 id / 문단 / 런 / 표 셀 주소)
4. 요청을 JSON Schema로 검증 → 실패 시 쓰기 0
5. 대상 런의 **내부 텍스트 구간만** 치환 (`&`·`<`·`>` 이스케이프, 필요 시 `xml:space="preserve"`)
6. 구조 검증(관계 dangling·콘텐츠 타입·XML well-formedness) → 실패 시 스냅샷 롤백 + `INTERNAL`
7. 이번 호출의 파트 매니페스트 diff → `meta.changedParts`
8. `export()` — 변경이 없으면 **원본 바이트 그대로**, 있으면 결정론적 재패키징

### 5.3 안전장치 (A006·A007 일부 선반영)

- ZIP 엔트리 이름: 절대경로·`..`·`.`·역슬래시·드라이브 문자·NUL 거부(`INVALID_PACKAGE`)
- 자원 한도: 파트 수 4,096 / 파트 64MB / 총 512MB / 타임아웃 30s (초과 시 `LIMIT_EXCEEDED`)
- XML 1.0 비표현 문자 → `UNSUPPORTED_VALUE`
- 외부 관계(`TargetMode="External"`)는 **해석만** 하고 다운로드하지 않는다
- 매크로(`vbaProject.bin`)는 **식별만** 하고 실행하지 않으며 `meta.unsupported`에 `preserved`로 보고
- 미지원 객체(차트·임베디드·노트·customXml·이미지·스타일·번호매기기)는 항상 `preserved`로 보고

---

## 6. 교차 런타임 (A006)

동일 편집(PPTX: `REPLACE_ME_RUN` → `브라우저 편집 ✓`, DOCX: `REPLACE_ME_DOCX` → 같은 텍스트)을
세 런타임에서 실행한 export SHA-256:

| 런타임 | PPTX export SHA-256 | DOCX export SHA-256 |
| --- | --- | --- |
| Node 22.16.0 (번들 실행) | `a1004a5c7b5e76dc…0f8e0a136` | `d52a0fe4dd32aace…0b75db489` |
| Chromium 1255 페이지 | **동일** | **동일** |
| Web Worker (DOM 없음) | **동일** | **동일** |

- 브라우저 번들(엔진 전체, `pptx`+`docx`+`core`): **121.5KB min / 41.2KB gzip**, 76 모듈, **Node 빌트인 0개**
- 재현: `docs/engineering-a/wo-0000/tools/cross-runtime.mjs` (수동 도구, CI 기본 잡 제외)
- 순수 SHA-256을 쓰는 이유가 여기 있다: `node:crypto`/`crypto.subtle`를 쓰면 런타임별 해시 비교가 성립하지 않는다.

---

## 7. 픽스처

| 파일 | 파트 | 구성 | 출처 |
| --- | --- | --- | --- |
| `fixtures/pptx/complex-deck.pptx` | 61 (XML 56 + 바이너리 5) | 슬라이드 5, 런 30, 표 5×3, 차트 1 + 임베디드 xlsx, PNG 2 + 썸네일, 노트 5 + 노트마스터, customXml 3, 테마/마스터/레이아웃 11, printerSettings | python-pptx 1.0.2로 작성 후 OOXML 정규화 |
| `fixtures/pptx/base-deck.pptx` | 58 | 단순 덱(생성 라이브러리 산출물 계열) | python-pptx 1.0.2 |
| `fixtures/docx/complex-report.docx` | 23 | 문단 11, 표 5×3, 섹션 2, 헤더 3 + 푸터 1, 이미지 1, 스타일 31, 번호매기기, 각주/미주, customXml, 썸네일 | python-docx 1.2.0 |
| `fixtures/docx/base-report.docx` | 26 | 단순 보고서(`docx@9.16.2` 계열 산출물) | python-docx 1.2.0 |

합성 문서이며 실제 Office 산출물의 다양성(스마트아트·3D·애니메이션 타임라인·OLE)은 아직 없다.
WO-0004A의 "정상 15종 + 비정상 별도" 요구는 이번 범위가 아니다.

---

## 8. 테스트 결과

```
typecheck (packages · node driver · workbench)  PASS
vitest run                                       80/80 PASS  (11 files)
build (workbench vite)                           PASS
```

| 파일 | 테스트 | 대상 |
| --- | --- | --- |
| `tests/core/contract.test.ts` | 14 | 계약 표면·해시·리비전·정체성·스키마 검증·엔진 표면·PartStore |
| `packages/opc/test/package.test.ts` | 8 | OPC 구조·결정론·경로 탈출·자원 한도·관계 해석 |
| `packages/opc/test/xml.test.ts` | 9 | 태그 스캔·외과적 치환·xml:space·멱등·오류 |
| `packages/pptx/test/preservation.test.ts` | 12 | 기존 PPTX 보존 편집·배치·멱등·오류 계약·인벤토리 |
| `packages/pptx/test/create.test.ts` | 2 | pptxgenjs 생성 → 같은 엔진으로 편집 |
| `packages/docx/test/preservation.test.ts` | 8 | 기존 DOCX 보존 편집·표 셀·머리글·오류 계약 |
| `packages/docx/test/create.test.ts` | 2 | docx 생성 → 같은 엔진으로 편집 |
| (B 기존) `xlsx` 17 + `tests/core` 8 | 25 | 회귀 없음 |

---

## 9. 알려진 한계

1. **구현된 편집 연산은 텍스트 런(문단·표 셀·머리글)뿐**이다. 스타일·채우기·이미지 교체·차트 데이터·
   슬라이드 추가/삭제/복제·도형 위치/크기는 `UNSUPPORTED_FEATURE`(WO-0002A/0003A 범위).
2. `a:t`/`w:t` 외 텍스트 컨테이너(`a:fld`, `w:instrText`, `mc:AlternateContent` 내부)는 스캔하지 않는다.
3. 중첩 그룹 도형의 shape id 충돌 가능성은 미검증(가장 가까운 `p:cNvPr` 사용).
4. 배치 롤백은 메모리 스냅샷(파트 맵 얕은 복사)이다. 대용량 트랜잭션 저널은 WO-0003A 범위.
5. Strict OOXML(ISO/IEC 29500 Strict), 암호화 패키지, 레거시 `.doc`/`.ppt`(OLE-CFB) 미지원·미검증.
6. **실기 렌더 검증 없음** — PowerPoint/LibreOffice가 이 환경에 없다. "열린다"의 증거는
   ① OPC 구조 검증 ② 재열기 ③ Open XML SDK schema-valid(PoC)까지이며,
   **픽셀/애니메이션 동등성은 UNVERIFIED**다.
7. 열 때·쓰기 때마다 전체 구조 검증을 돈다. 416파트 덱에서 open+1런 편집이 161ms(PoC 실측)로,
   변경 파트 + 관계 인접 파트만 검증하는 최적화가 필요하다(WO-0005A 성능 항목).
8. `ooxml-validate` 바이너리는 체크섬만 확인했고 Sigstore attestation은 검증하지 못했다.

---

## 10. B(통합)에게 요구하는 것

1. `@pkpilot0026/pptx/create`·`@pkpilot0026/docx/create`를 Workbench에서 쓸 경우 **지연 로딩**
   (`import()` 또는 별도 청크)으로 불러오기 — 생성 라이브러리가 초기 번들에 들어가면 +86~123KB gzip.
2. Vite alias에 `./create` 엔트리 추가(현재 `apps/workbench/vite.config.ts`는 xlsx만 매핑).
3. CI 야간 잡(Node 24)에 `npx ooxml-validate` 오라클 추가 + **음성 통제**(필수 요소 제거 시 실패) 포함.
4. XLSX 엔진을 `PartStore`/`ExecutionResult`로 옮길 때 `packages/opc`의 `PackagePartStore`를 그대로 쓰기.
5. 루트 `package-lock.json` 변경은 A의 OSS 의존성 추가에 따른 것이다(§3 표).

---

## 11. 재현

```bash
npm ci
npm run typecheck        # tsc -b packages/tsconfig.json + node driver + workbench
npm test                 # 80 tests
npm run build            # workbench
CHROMIUM_PATH=/path/to/chrome node docs/engineering-a/wo-0000/tools/cross-runtime.mjs   # 수동
```
