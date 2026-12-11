# WO-0000A — QA REPORT (Gate A0)

**PKPilot0026 · Pickle A** · 2026-12-11 · Baseline `136361f` (beta) → `feat/wo-0000-a`

Lean QA 정책(워크오더 §7)을 따른다: 변경 영향 범위 중심, 기존 PASS 증거 재사용, Mock으로 실제 E2E를
대체하지 않는다. 모든 수치는 이 저장소에서 실제 실행한 결과다.

---

## 1. 실행한 검증 (전부 PASS)

| # | 검증 | 명령 | 결과 |
| --- | --- | --- | --- |
| 1 | 타입체크 (packages) | `npm run typecheck:packages` | PASS |
| 2 | 타입체크 (node 드라이버, B 소유) | `npm run typecheck:node` | PASS (회귀 없음) |
| 3 | 타입체크 (workbench, B 소유) | `npm run typecheck:apps` | PASS (회귀 없음) |
| 4 | 단위·통합 테스트 | `npm test` | **80/80 PASS** (A 55 + B 25) |
| 5 | 경계 검사(DOM·Node 비의존) | `tests/core/purity.test.ts` | PASS (A 코드 위반 0) |
| 6 | 워크벤치 빌드 | `npm run build` | PASS |
| 7 | 교차 런타임 (Node·Page·Worker) | `node docs/engineering-a/wo-0000/tools/cross-runtime.mjs` | PASS — 세 런타임 export SHA-256 동일 |
| 8 | 브라우저 번들 위생 | esbuild metafile | Node 빌트인 0개, 121.5KB min / 41.2KB gzip |

E2E(Playwright 6종)는 B 소유이며 로컬에서는 실행하지 않았다. CI의 `e2e` 잡이 검증한다.

---

## 2. 계약 적합성 (CC-01~CC-08)

| 항목 | 검증 방법 | 결과 |
| --- | --- | --- |
| CC-01 정체성 명시 | `tests/core/contract.test.ts` — 세션 인벤토리에 `documentId`·`revision`·객체 locator가 모두 실림 | PASS |
| CC-02 쓰기 전 스키마 검증 | `validateSchema` 단위 검증 + `setText({slideIndex:0})` → `INVALID_REQUEST`, 파트 무변경 | PASS |
| CC-03 바이트 보존 | PPTX 60/61·DOCX 22/23 파트 바이트 동일 | PASS |
| CC-04 미지원 기능 생존 | `meta.unsupported`에 chart/embed/notes/customXml/image/style/numbering이 `preserved`로 보고 | PASS |
| CC-05 리비전 콘텐츠 주소 | `revisionAfter` ≠ `revisionBefore`, export 바이트 해시와 일치 | PASS |
| CC-06 실패는 무변경 | 오류 4종 후 파트 매니페스트 `identicalPayload: true`, export = 입력 바이트 | PASS |
| CC-07 배치 원자성 | 2번째 명령 실패 → `BATCH_CONFLICT`, 파트 무변경 | PASS |
| CC-08 엔진 간 동일 계약 | `PackagePartStore`가 계약 `PartStore` 메서드 전부 구현, pptx/docx가 같은 `DocumentSession` | PASS |

---

## 3. 보존 검증 (핵심 수치)

### 3.1 기존 PPTX (`fixtures/pptx/complex-deck.pptx`, 61파트)

| 계층 | 검증 | 결과 |
| --- | --- | --- |
| 파트 해시 | 편집 1회 후 매니페스트 diff | 변경 **1**(`ppt/slides/slide3.xml`), 추가 0, 삭제 0, **60 파트 바이트 동일** |
| 파트 내부 | 편집 구간이 대상 런 내부에 머묾(접두·접미 문자열 동일) | PASS |
| 재열기 | export → `PptxDocument.open` → 같은 텍스트·5슬라이드·구조 검증 | PASS |
| 표 | 셀 1개 런 편집 후 표 셀 15개 유지 | PASS |
| 공백 | 앞뒤 공백 값 → `xml:space="preserve"` 자동 추가 | PASS |
| 멱등 | 같은 값 재설정 → `changedParts: []`, export 바이트 동일 | PASS |
| No-op export | 편집 없이 export → **입력 바이트와 완전 동일** | PASS |
| 미지원 객체 | 차트·임베디드 워크북·노트·customXml·테마·썸네일 파트가 changed 목록에 없음 | PASS |

### 3.2 기존 DOCX (`fixtures/docx/complex-report.docx`, 23파트)

| 계층 | 결과 |
| --- | --- |
| 문단 런 편집 | `word/document.xml` 1개만 변경, **22 파트 바이트 동일**, 재열기 PASS |
| 표 셀 편집 | 표 5×3 구조·형제 셀 유지(셀 런 15개) |
| 머리글 편집 | `word/header1.xml`만 변경(본문·2번째 섹션 머리글 불변) |
| 오류 계약 | `PART_NOT_FOUND`·`TARGET_NOT_FOUND`·`UNSUPPORTED_VALUE`·`STALE_REVISION` → 파트 무변경 |
| 멱등·No-op export | PASS |

### 3.3 생성 경로 (별도 Capability)

| 검증 | 결과 |
| --- | --- |
| `createPptx` → 열기 → 편집 → export → 재열기 | PASS (슬라이드 2, 텍스트 편집 반영) |
| `createDocx` → 열기 → 편집 → export → 재열기 | PASS |
| 생성물 구조 | 관계 dangling 0, 미등록 콘텐츠 타입 0 |

---

## 4. 교차 런타임 (A006)

| 런타임 | PPTX export SHA-256 | DOCX export SHA-256 |
| --- | --- | --- |
| Node 22.16.0 | `a1004a5c7b5e76dc1a1d1f20aba9a81a1da010ed604ccc92b5d772f0f8e0a136` | `d52a0fe4dd32aace245e76346265f7277e1972c017ceb4721c0e968b075db489` |
| Chromium 1255 (page) | 동일 | 동일 |
| Web Worker (no DOM) | 동일 | 동일 |

번들: 121,474 bytes min / 41,202 bytes gzip, 76 모듈, Node 빌트인 0개.

---

## 5. NOT RUN / UNVERIFIED (PASS로 간주하지 않음)

| 항목 | 상태 | 이유 |
| --- | --- | --- |
| PowerPoint/LibreOffice 실제 렌더·편집 | **NOT RUN** | 실행 환경에 오피스 제품 없음. 구조 검증·재열기·Open XML SDK(PoC)까지만 |
| CI E2E(Playwright 6종) | **NOT RUN(로컬)** | B 소유, CI 잡에서 수행 |
| Open XML SDK 스키마 재검증(이 커밋 산출물) | **NOT RUN** | `ooxml-validate`는 Node ≥24 + .NET 필요. PoC에서 원본·편집본 valid 확인 |
| `ooxml-validate` 바이너리 Sigstore attestation | **UNVERIFIED** | 체크섬만 확인 |
| 100MB+ 미디어·수천 파트 문서 | **NOT RUN** | 자원 한도만 구현, 스트레스 미측정 |
| 실사용 Office 문서(스마트아트·3D·OLE·애니메이션) | **NOT RUN** | 픽스처에 없음(WO-0004A 범위) |

---

## 6. 회귀

- B의 기존 테스트 25종(xlsx 모델 12·ExcelJS PoC 5·purity 4·scaffold 4) 전부 통과 — 계약 교체가
  B 코드에 영향을 주지 않았다(`packages/xlsx`는 `@pkpilot0026/contracts`를 import하지 않는다).
- `apps/workbench` 타입체크·빌드 통과 — A 변경이 B의 번들에 영향 없음.
- 루트 `package-lock.json`만 변경됨(OSS 의존성 추가). 워크플로·루트 설정은 손대지 않았다.

---

## 7. 품질 목표 (WO-0004A 표 중 이번 범위에서 측정 가능한 것)

| 지표 | 목표 | 실측 |
| --- | --- | --- |
| Required Command Tests | 100% PASS | 100% (편집 명령 테스트 22종 전부) |
| Supported Fixture Reopen | 100% | 100% (PPTX/DOCX 각 2종) |
| No-op Original Byte Preservation | 100% | 100% |
| Unrelated Part Changes | 0 | 0 |
| Relationship Errors | 0 | 0 |
| Data Loss / Image Loss | 0 | 0 (파트 해시 기준) |
| False Success | 0 | 오류 계약 4종 모두 무변경 확인 |
