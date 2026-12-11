# WO-0000B QA 리포트 (Gate B0)

| 항목 | 결과 |
| --- | --- |
| 검증일 | 2026-12-11 (KST) |
| 로컬 런타임 | Node v24.11.0 / npm 11.6.1 / Linux x64 |
| CI 런타임 | GitHub Actions `ubuntu-latest`, **Node 20** · **Node 24** 매트릭스 |
| 브라우저 | Playwright Chromium 160.0.8195.19 (headless shell) |
| 판정 | **PASS** |

---

## 1. 실행한 검증

| # | 명령 | 기대 | 결과 |
| --- | --- | --- | --- |
| Q1 | `npm ci` | lockfile 그대로 설치 | PASS |
| Q2 | `npm run typecheck:packages` (`tsc -b packages/tsconfig.json`) | 6개 패키지 strict 통과 | PASS (오류 0) |
| Q3 | `npm run typecheck:node` (ExcelJS 드라이버 + PoC + 테스트) | Node 타입 포함 통과 | PASS |
| Q4 | `npm run typecheck:apps` (워크벤치, DOM lib) | 통과 | PASS |
| Q5 | `npm test` (Vitest) | 전체 통과 | PASS — **25/25** |
| Q6 | `npm run build` | Vite production build | PASS — `index.html 0.64 kB`, CSS 13.1 kB(gzip 3.4), JS 239 kB(gzip 75.0) |
| Q7 | `npm run test:e2e` | 브라우저 스모크 6건 | PASS — **6/6** |
| Q8 | `npm run poc:xlsx` | 실제 .xlsx 생성·재읽기 | PASS — 왕복 차이 0 |

### 1.1 Vitest 상세 (25건)

| 파일 | 건수 | 내용 |
| --- | --- | --- |
| `packages/xlsx/test/model.test.ts` | 12 | A1 주소 왕복, 수식 판별, CSV 이스케이프/BOM, 비교·요약, 시트 생성 |
| `packages/xlsx/test/exceljs-poc.test.ts` | 5 | 왕복 무손실, 수식·서식·병합·틀 고정·열 너비 보존, 커밋된 fixture 재읽기, 2,001행 규모, 드라이버 역량 |
| `tests/core/purity.test.ts` | 4 | DOM/Node 전역 금지, base tsconfig에 DOM 없음, 패키지 tsconfig 상속, 드라이버 분리 |
| `tests/core/scaffold.test.ts` | 4 | 요구 경로 30개 존재, workspaces/ESM/엔진, npm 고정(타 패키지 매니저 lock 없음), 스코프 |

### 1.2 Playwright 상세 (6건)

| 테스트 | 검증 |
| --- | --- |
| 헤더·툴바·3단 패널·그리드 | 제목, 헤더/툴바/탐색기/미리보기/검사기/상태바, 표 렌더, **Hero 부재** |
| 시트 탭 4개 | 탭 수 4, `매출 요약` 선택 상태, 내용 전환(`B004 XLSX OSS PoC`), 상태바 `시트 3/4` |
| 셀 선택 → 검사기 | F2 클릭 시 주소·수식 `SUM(B2:E2)`·값 `55,470,000`, 방향키로 F3 이동 |
| 테마 유지 | 토글 → `data-theme="dark"`, 새로고침 후에도 유지(localStorage) |
| 확대/CSV | 100% → 120%, 다운로드 파일명 `매출 요약.csv` |
| 좁은 화면(430×900) | 미리보기만 표시 → `검사기` 탭 클릭 시 검사기 표시, 미리보기 숨김 |

## 2. 결함과 조치 (이번 Gate에서 잡은 것)

| # | 결함 | 원인 | 조치 |
| --- | --- | --- | --- |
| D1 | 왕복 비교에서 병합 셀 3건 차이 | ExcelJS가 병합 범위의 모든 셀에 앵커 값을 반환 | 리더가 슬레이브 셀을 비우도록 정규화 → 차이 0 |
| D2 | 모델 셀 수 131 vs 130 | 합계 행만 6열(성장률 열 누락) | 합계 행에 빈 셀 추가해 열 폭 통일 |
| D3 | 워크벤치 typecheck 실패 | `vite` 두 버전(7/8) 공존 → Plugin 타입 불일치 | 워크벤치를 Vite 8 + plugin-react 6로 정렬 |
| D4 | e2e 웹서버 기동 실패 | `npm run preview -- --host …`가 npm 11에서 인자로 해석 | preview 스크립트에 플래그 내장 |
| D5 | 모바일에서 패널 탭 클릭 불가 | 430px에서 툴바가 넘쳐 탭이 화면 밖으로 밀림 | 모바일에서 비필수 툴바 항목 숨김(`desktop-only`) |
| D6 | 모바일에서 미리보기 패널이 숨지 않음 | Preview 루트에 `panel` 클래스 누락 | `panel panel--preview` 부여 |
| D7 | purity 테스트 오탐 | 정규식이 주석 속 `word/document.xml`을 DOM 사용으로 오인 | DOM 전역 접근 패턴으로 정밀화 |
| D8 | 다크 테마에서 셀 숫자가 보이지 않음 | `body`의 어두운 `color` 계산값이 종이 캔버스로 상속됨(토큰만 덮어써서는 해결 안 됨) | `.sheet__scroll`에 `color: var(--text)`를 다시 지정 |
| D9 | 다크 테마에서 시트 탭 바까지 종이 팔레트를 사용 | 문서 토큰 범위가 패널 전체에 걸렸음 | 토큰 범위를 `.sheet__scroll`로 축소, 캔버스는 테마별 배경 |
| D10 | 모바일(390px)에서 문서 폭이 445px로 넘침 | 헤더의 보조 칩(시트·수식)과 툴바가 줄바꿈되지 않아 최소 폭을 밀어냄 | 좁은 화면에서 보조 칩 숨김 + 툴바 `flex-wrap`, `document.scrollWidth == 390` 확인 |

## 3. 확인하지 못한 것 (NOT TESTED / NOT RUN)

| 항목 | 상태 | 사유 |
| --- | --- | --- |
| Tauri 데스크톱 빌드 | **NOT RUN** | Rust 툴체인 없음, `bundle.active=false` PREP 스캐폴드 |
| 브라우저에서의 XLSX 열기(파일 선택) | **미구현** | Gate B1 — 현재 ExcelJS는 Node 드라이버만 |
| LibreOffice/Excel 실물 대조 | **NOT TESTED** | 컨테이너에 오피스 앱 없음. 왕복은 ExcelJS 자기 참조 검증 |
| 대용량(10만 행)·메모리 | **NOT TESTED** | 2,001행까지 확인 |
| 스크린 리더·키보드 전체 탐색 | 부분 | 방향키 셀 이동·포커스 링만 확인 |
| PPTX/DOCX 프리뷰 실연동 | **NOT TESTED** | 후보 비교만 수행 |

## 4. CI·배포 결과

| 항목 | 결과 |
| --- | --- |
| CI 48790031046 (PR #1) | **SUCCESS** — `typecheck · test · build (Node 20)`, `(Node 24)`, `Playwright smoke` 전부 통과 |
| 첫 배포 48790256580 | build SUCCESS / deploy FAILURE — `github-pages` 환경이 `main`만 허용 |
| 재배포 48790445669 | **SUCCESS** — `beta` 규칙 추가 후 `workflow_dispatch` |
| 라이브 | **https://hyangdan2.github.io/PKPilot0026/** HTTP 200, 콘솔 오류 0 |
| 증거 | `downloads/pkpilot0026_wo0000b_workbench.png`(+`_dark`, `_mobile`) |

CI 첫 실행 2건은 문서 4종이 없어 `scaffold.test.ts` 1건만 실패했다. 문서 커밋 후 25/25로 통과했다.

## 5. 판정

Gate B0의 요구 항목(B004–B008)은 모두 로컬에서 재현 가능한 형태로 통과했다.
제품 코드의 미구현 영역(브라우저 IO, 편집, Tauri 빌드)은 Gate B1/B2로 넘긴다.
