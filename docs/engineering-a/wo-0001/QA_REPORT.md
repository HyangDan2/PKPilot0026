# WO-0001A — QA REPORT (Gate A1)

**PKPilot0026 · Pickle A** · 2026-12-11 · Baseline `950abd6` (beta) → `feat/wo-0001-a`

Lean QA 정책(워크오더 §7)을 따른다: 변경 영향 범위 중심, 기존 PASS 증거는 기준선 확인 후 재사용,
Mock으로 실제 문서 E2E를 대체하지 않는다. 아래 수치는 모두 이 저장소에서 실제로 실행한 결과다.

---

## 1. 실행한 검증

| # | 검증 | 명령 | 결과 |
| --- | --- | --- | --- |
| 1 | 타입체크 (packages) | `npm run typecheck:packages` | **PASS** |
| 2 | 타입체크 (node 드라이버, B 소유) | `npm run typecheck:node` | **PASS** (회귀 없음) |
| 3 | 타입체크 (workbench, B 소유) | `npm run typecheck:apps` | **PASS** (회귀 없음) |
| 4 | 타입체크 (CLI) | `npx tsc -p apps/cli/tsconfig.json` | **PASS** |
| 5 | 단위·통합 테스트 | `npm test` | **148/148 PASS** (19 파일) |
| 6 | 경계 검사(DOM·Node 비의존) | `tests/core/purity.test.ts` | **PASS** (A 코드 위반 0) |
| 7 | 워크벤치 빌드 | `npm run build` | **PASS** — 239.46 kB / gzip 75.04 kB |
| 8 | B 소유 E2E 스모크 | `npm run test:e2e` | **6/6 PASS** (Chromium) |
| 9 | 브라우저 4런타임 | `node docs/engineering-a/wo-0001/tools/browser-gate-a1.mjs` | **PASS** — 동일 export 해시, Node 빌트인 0 |
| 10 | A0 교차 런타임 회귀 | `node docs/engineering-a/wo-0000/tools/cross-runtime.mjs` | **PASS** — A0 해시와 동일 |

테스트 증가: A0 80 → **148** (+68, 8개 파일).

| 신규 테스트 파일 | 건수 | 대상 |
| --- | --- | --- |
| `packages/core/test/document-kernel.test.ts` | 9 | A101 커널 규칙 |
| `packages/opc/test/shapes.test.ts` | 9 | A105 스캐너(실제 덱 + 합성 슬라이드) |
| `packages/opc/test/relationships.test.ts` | 10 | A102·A103 관계/콘텐츠 타입 |
| `packages/pptx/test/inventory.test.ts` | 7 | A105 엔진 인벤토리 |
| `packages/pptx/test/text-replace.test.ts` | 14 | A106 찾기/치환 |
| `packages/pptx/test/integrity.test.ts` | 10 | A108 무결성·위험 요소 |
| `packages/pptx/test/export-reopen.test.ts` | 5 | A104·A107 생성/재열기 |
| `tests/core/cli.test.ts` | 4 | A110 CLI headless |

---

## 2. Gate A1 — 항목별

| 항목 | 판정 | 검증 방법 | 결과 |
| --- | --- | --- | --- |
| 실제 PPTX 신규 생성 | **PASS** | `createPptx`(표·노트) → `PptxDocument.open` → `validate()` | 통과, 표 행 3 · 노트 파트 존재 |
| 기존 PPTX Import | **PASS** | 61파트 복합 덱 열기 + 구조 검증 | 오류 0 |
| Slide / Shape 조회 | **PASS** | `slides()` 5, `shapes()` 15(표 1·차트 1·그림 2), `runs()` 30 | 좌표·이름·placeholder·표 행/열 일치 |
| 지정 Text 편집 | **PASS** | `text.set`(런) · `text.replace`(단일 런 다중 일치·표 셀) | `a:rPr` 유지, 재열기 확인 |
| Export / Reopen | **PASS** | 편집 → export → open → export | 리비전·바이트 동일 |
| 미대상 객체 유실 0 | **PASS** | 파트 매니페스트 diff | 60/61 동일, added/removed 0 |
| Browser 실행 | **PASS** | Node·Page·Worker·Workbench 4런타임 | export 해시 `4ca7f5de…` 동일 |
| B Static Workbench 연동 | **부분 / B 이관** | 빌드된 `apps/workbench/dist/index.html`에서 번들 실행 | 엔진 실행 PASS, PPTX UI 배선은 B 범위 |

---

## 3. 품질 목표 (워크오더 A4 표를 A1 범위에서 선반영)

| 지표 | 목표 | 실측 | 근거 |
| --- | --- | --- | --- |
| Required command tests | 100% PASS | 148/148 | `npm test` |
| Supported fixture reopen | 100% | 3종(원본·편집·생성) | `export-reopen.test.ts` |
| No-op 원본 바이트 보존 | 100% | 2종(fixture·생성물) | `preservation.test.ts`, `export-reopen.test.ts` |
| Unrelated part changes | 0 | 0 | 60/61 동일 |
| Relationship errors | 0 | 0 | 편집 후 `validate().ok` |
| Image loss | 0 | 0 | PNG 2 + 썸네일 파트 diff 없음 |
| Data loss | 0 | 0 | 표·차트·노트·customXml 파트 diff 없음 |
| False success | 0 | 0 | 실패 4경로에서 `ok:false` + 무변경 |

---

## 4. 계약 적합성 (CC-01~CC-08, A1 영향분)

| 항목 | A1에서 추가된 증거 | 결과 |
| --- | --- | --- |
| CC-01 정체성 명시 | `pptx.slide.inspect`·`text.find` 응답의 `(slideIndex, shapeId, paragraphIndex, runIndex)` | PASS |
| CC-02 쓰기 전 스키마 검증 | 커널 테스트 9건 + `text.replace`의 `exact` 같은 미허용 필드 거부 | PASS |
| CC-03 바이트 보존 | 편집 60/61, 브라우저 4런타임 동일 | PASS |
| CC-04 미지원 기능 생존 | 차트·임베디드·노트·customXml·이미지·매크로 보고 | PASS |
| CC-05 리비전 콘텐츠 주소 | `meta.revisionAfter` == export 해시 == 재열기 리비전 | PASS |
| CC-06 실패는 무변경 | 4경로 실패 후 export == 입력 | PASS |
| CC-07 배치 원자성 | `setBatch` 기존 테스트 유지(실패 시 부분 편집 0) | PASS |
| CC-08 엔진 간 동일 계약 | 커널은 포맷 무관(`DocumentKernel`), pptx가 첫 적용 | PASS |

---

## 5. 미검증 / 이관 (NOT RUN / B)

| 항목 | 상태 | 이유 · 다음 |
| --- | --- | --- |
| 실제 Microsoft PowerPoint에서 재열기 | **NOT RUN** | 환경에 Office 없음. WO-0004A 골든 픽스처/외부 검증에서 확인 |
| Open XML SDK 스키마 검증 (편집 산출물) | **NOT RUN** | A0에서 생성물 3건 오류를 확인한 이력만 있음. WO-0004A |
| B Workbench의 PPTX 화면 배선 | **B 이관** | `apps/workbench`는 B 소유. `HANDOFF_TO_B.md` §4 |
| Tauri WebView | **NOT RUN** | WO-0005A A501~A506 |
| 대용량 문서 성능 | **NOT RUN** | A1 범위 아님. 61파트 기준 측정만(호출당 < 60ms) |

---

## 6. 실행 환경 메모

- CI는 Node 20/24 매트릭스에서 `npm ci → typecheck → test → build → e2e`를 돈다(변경 없음).
- 로컬 QA는 Node 20.19.0, Chromium 160(Playwright headless shell), Debian glibc 2.41에서 수행했다.
- 브라우저 증거 파일: [`evidence/browser-gate-a1.json`](./evidence/browser-gate-a1.json)
  (생성 시각·런타임별 수치·번들 크기·Node 빌트인 목록 포함).
