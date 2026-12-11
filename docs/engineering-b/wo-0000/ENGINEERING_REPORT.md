# WO-0000B 엔지니어링 리포트 — Repository Bootstrap & Product Foundation

| 항목 | 값 |
| --- | --- |
| 대상 저장소 | `HyangDan2/PKPilot0026` (Public) |
| 제품 | HD2Lab Office Standalone R1.0 |
| Gate | **B0** (B004–B008) |
| 작성 | Pickle B |
| 작성 시각 | 2026-12-11 (KST) |
| 브랜치 | `main` 기준선 → `beta` → `feat/wo-0000-b` → PR #1 → `beta` |

---

## 1. 저장소·브랜치

| 브랜치 | SHA | 내용 | 규칙 |
| --- | --- | --- | --- |
| `main` | `e3992cc` | `.gitignore`, `README.md`, `.nvmrc` 기준선 | PO 승인 전 추가 병합 금지 |
| `beta` | `e3992cc` | `main`에서 분기 | 통합·배포 기준 |
| `feat/wo-0000-b` | `c400a05` → `ab89f46`(CI) → `850a03a`(Pages) → 문서 커밋 | WO-0000B 전체 | PR #1로 `beta` 반영 |

`main`은 이후 손대지 않았다. 배포는 `beta` 푸시로만 일어난다.

## 2. 모노레포 구조

npm workspaces(단일 `package-lock.json`), ESM(`"type": "module"`), TypeScript `strict`.

```
packages/
  contracts/  core/  opc/  pptx/  docx/     ← Pickle A (placeholder, 최소 스캐폴드)
  xlsx/                                    ← Pickle B (모델 + ExcelJS 드라이버, 실제 동작)
apps/
  workbench/                               ← Pickle B (React+Vite 워크벤치)
  desktop/                                 ← Pickle B (Tauri v2 PREP, 빌드 안 함)
  cli/                                     ← Pickle A (placeholder)
adapters/mcp/                              ← Pickle A (placeholder)
fixtures/{xlsx,pptx,docx}/                 ← xlsx는 실물 fixture, pptx/docx는 예약
tests/core/, tests/e2e/                    ← Vitest 경계·스캐폴드 / Playwright 스모크
docs/{engineering-a,engineering-b/wo-0000,release}/
.github/workflows/{ci.yml,deploy-pages.yml}
```

### 2.1 실행 환경 확정

| 항목 | 값 | 근거 |
| --- | --- | --- |
| Node.js | **≥ 20.19** (엔진 하한), CI 매트릭스 **20 + 24** | Vite 8 요구(`^20.19 \|\| >=22.12`), Pickle A `ooxml-validate 0.0.5`는 24 검증 라인 |
| 로컬 검증 런타임 | v24.11.0 (npm 11.6.1) | 컨테이너 `/workspace/node/bin` |
| 패키지 매니저 | npm (lockfileVersion 3) | Pickle A 합의 |
| TypeScript | 5.9.3, `strict`, `noUncheckedIndexedAccess`, `verbatimModuleSyntax` | — |
| 번들러 | Vite 8.4.2 + @vitejs/plugin-react 6.3.1 | — |
| UI | React 19.3.1 | — |
| 단위 테스트 | Vitest 4.1.12 | — |
| E2E | Playwright 1.66.0 (Chromium headless shell 160) | — |
| XLSX 엔진 | ExcelJS 4.4.0 (MIT) | 아래 B004 |

## 3. 패키지 경계 (Pickle A 합의 반영)

- `packages/*`는 **Browser · Node · Tauri WebView 공용 순수 TypeScript**: `tsconfig.base.json`의
  `lib`에서 `DOM` 제외, `types: []`. `node:*`/`fs`/`window`/`document`/`process`/`Buffer` 사용 금지.
- 강제 수단: [`tests/core/purity.test.ts`](../../tests/core/purity.test.ts)가 `packages/*/src`를
  정규식 스캔(위반 시 빌드 실패) + base tsconfig 검사.
- 예외는 **`packages/xlsx/src/exceljs`**(Node 전용 드라이버) 하나뿐이며,
  `packages/xlsx/tsconfig.json`의 `exclude`로 순수 빌드에서 빠지고 `tsconfig.node.json`에서 따로 검사한다.
  `npm run typecheck:node`가 이 파일을 검사한다.
- 입출력 경계는 전부 `Uint8Array`(파일 경로·Blob·DOM 비의존). `XlsxCodec` 계약은
  [`packages/xlsx/src/codec.ts`](../../packages/xlsx/src/codec.ts).
- 상호 참조: `packages/tsconfig.json`이 6개 패키지를 project reference로 묶고(`tsc -b`),
  각 패키지는 `@pkpilot0026/*` 이름으로 서로를 import한다. 앱은 `exports`/`paths`로 소스를 본다.

## 4. B004 — ExcelJS 실행 PoC (실측)

`npm run poc:xlsx` → `packages/xlsx/poc/generate-fixtures.ts`.

| 항목 | 결과 |
| --- | --- |
| 시트 | 4 (`표지`·`매출 요약`·`일정`·`체크리스트`) |
| 셀 / 수식 / 병합 | 131 / 15 / 1 |
| 파일 크기 | **10,730 bytes** (gzip 9,397) |
| write | 32–44 ms |
| read | 30–41 ms |
| **왕복 차이** | **0건** (`diffWorkbooks`, 수식 캐시 결과 포함 비교) |
| ZIP 시그니처 | `PK\x03\x04` 확인 |

### 4.1 B005 — 보존 범위 (왕복 후 실측)

| 요소 | 보존 | 검증 위치 |
| --- | --- | --- |
| 수식 텍스트(`SUM(B2:E2)`, `(E2-B2)/B2`) | ✅ | `exceljs-poc.test.ts` |
| 수식 캐시 결과 | ✅ | 동일 |
| 숫자 표시 형식(`#,##0`, `0.0%`) | ✅ | 동일 |
| 글꼴 bold/italic/color | ✅ | 동일 |
| 채움색(solid pattern) | ✅ | 동일 |
| 병합(`A1:D1`) + 슬레이브 셀 비움 규약 | ✅ | 동일 |
| 틀 고정(행/열), 열 너비, 탭 색 | ✅ | 동일 |
| 2,001행 규모 | ✅ 161 ms / 88,967 bytes | 동일 (예산 20초) |
| 차트·조건부 서식·이미지·데이터 유효성 | ⛔ 이번 Gate 범위 아님(모델에 미표현) | — |

규약 하나를 정했다: **병합 범위의 슬레이브 셀은 모델에서 비운다**(ExcelJS는 앵커 값을 모든
셀에 돌려주므로, 그대로 두면 왕복 비교가 성립하지 않는다). 드라이버가 읽을 때 정규화한다.

## 5. B006·B007 — OSS 후보 비교 (npm 레지스트리 실측, 2026-12-11)

### XLSX

| 후보 | 버전 | 라이선스 | 주간 DL | 판정 |
| --- | --- | --- | --- | --- |
| **exceljs** | 4.4.0 | **MIT** | 31.8M | **채택** — 읽기·쓰기·수식·서식·병합 모두 왕복 확인 |
| xlsx (SheetJS) | 0.18.5 | Apache-2.0 | 14.5M | 보류 — npm 배포판이 0.18.5에 멈춰 있고 최신판은 CDN 배포 |
| write-excel-file | 4.1.12 | MIT | 3.7M | 보류 — 쓰기 전용(읽기 없음) |
| xlsx-populate | 1.21.0 | MIT | 351K | 보류 — 유지보수 정체 |
| node-xlsx | 0.25.0 | Apache-2.0 | 709K | 보류 — SheetJS 래퍼(동일한 0.18.5 계열) |

### PPTX / DOCX 브라우저 프리뷰

| 후보 | 버전 | 라이선스 | 주간 DL | 판정 |
| --- | --- | --- | --- | --- |
| **pptx-preview** | 1.0.7 | ISC | 343K | PPTX 프리뷰 1순위 후보 |
| pptxjs | 0.0.0 | ISC | 2.4K | 제외 — npm 패키지가 `0.0.0`(내용 없음), 저장소 직접 의존 필요 |
| **docx-preview** | 0.4.1 | Apache-2.0 | 4.8M | DOCX 프리뷰 1순위 후보 |
| mammoth | 1.13.1 | BSD-2-Clause | 18.1M | 차선 — HTML 의미 변환, 레이아웃 정밀도 낮음 |
| docx | 9.16.2 | MIT | 14.3M | 용도 다름(생성 전용) |

### Grid UI (라이선스 호환만 통과시킴)

| 후보 | 버전 | 라이선스 | 주간 DL | 판정 |
| --- | --- | --- | --- | --- |
| @tanstack/react-table | 9.3.1 | MIT | 40.4M | 후보 — headless, 번들 최소 |
| @glideapps/glide-data-grid | 6.0.3 | MIT | 744K | 후보 — canvas 가상화, 대량 셀 |
| ag-grid-community | 37.0.0 | MIT | 5.5M | 후보 — 기능 많지만 번들 큼 |
| react-data-grid | 7.0.0-beta.64 | MIT | 825K | 보류 — 베타 |
| @univerjs/core | 1.6.3 | Apache-2.0 | 1.0M | 보류 — 통합 비용 큼 |
| luckysheet | 2.1.13 | **미표기** | 6.8K | **제외** — 라이선스 필드 없음(법적 리스크) |
| x-spreadsheet | — | 정보 없음 | — | 제외 |

**라이선스 판정**: MIT / Apache-2.0 / BSD-2 / ISC는 사내 제품에 포함 가능(저작권 고지 유지).
GPL 계열·비영리 라이선스(Handsontable 등)·라이선스 미표기는 배제했다.
채택은 Gate B1에서 확정하며, B0 워크벤치는 **의존성 없는 최소 그리드**로 골격만 세웠다.

## 6. B008 — 워크벤치 골격

- 스택: React 19 + Vite 8, 정적 산출물(`apps/workbench/dist`), `base: '/PKPilot0026/'`.
- HD2Lab 디자인 시스템: `src/styles/tokens.css`에 Soft Iris(라이트)/Navy & Lavender(다크) 토큰.
- 구성: 글래스 헤더(Hero 없음) · 툴바(비활성 예정 버튼은 Gate 표기) · **탐색기/미리보기/검사기 3단** · 상태바.
- 문서 캔버스는 테마와 무관하게 파일의 색을 그대로 보여준다(종이 느낌, 서식 왜곡 방지).
- 모바일(≤860px): 패널을 세그먼트 탭으로 전환, 툴바는 필수 항목만 남기고 줄바꿈하며,
  헤더 보조 칩을 숨겨 문서 폭이 뷰포트(390px)를 넘지 않게 한다.
- 실제 동작: 시트 전환, 셀 선택(마우스·방향키), 검사기 연동, 확대 80/100/120%, CSV 내보내기, 테마 유지.

## 7. CI / 배포

- `ci.yml`: Node **20·24 매트릭스**에서 `typecheck → test → build`, 이어서 Chromium 설치 후 Playwright 스모크.
- `deploy-pages.yml`: `beta` 푸시 → build → `configure-pages` → `upload-pages-artifact` → `deploy-pages`.
- 워크플로 2개는 GitHub App에 `workflows` 권한이 없어(푸시 403) **웹 세션으로 커밋**했다
  (`ab89f46`, `850a03a`). 이후 커밋은 일반 푸시로 가능하다.

## 8. 남은 일 (Gate B1 이후)

1. 브라우저용 XLSX 코덱 — ExcelJS는 번들 가능하지만 Buffer 폴리필이 필요. `fflate` + 자체 OPC로
   가는 편이 Tauri/번들 크기에 유리(아래 A 연동 참고).
2. Grid UI 채택 확정 및 셀 편집·가상화.
3. PPTX/DOCX 프리뷰 통합(pptx-preview, docx-preview) + 대용량 지연 로딩.
4. Tauri v2 실빌드(현재 PREP ONLY, Rust 툴체인 없음).

## 9. Pickle A 연동 준비 (WO-0000A 선행 검증 반영)

- A는 `fflate 0.8.4`(MIT) + `fast-xml-parser 5.12.1`(MIT) + `PartStore`/`XlsxEngineSurface` 계약을
  `packages/contracts`에 올릴 예정이며, **원본 보존 기준은 비대상 OPC 파트 페이로드 바이트 동일**이다.
- B의 XLSX 계층은 그 기준 위에 얹히도록 만들었다: 모델(`model.ts`)과 바이트 경계(`codec.ts`)가
  분리되어 있어, `PartStore`가 들어오면 ExcelJS 드라이버를 "OPC 파트 직독" 구현으로 교체하거나
  병행 등록할 수 있다. 워크벤치는 `XlsxCodec` 인터페이스만 알면 된다.
- CI는 Node 24 라인을 매트릭스에 넣어 `ooxml-validate 0.0.5` 검증과 같은 런타임에서 돈다.
