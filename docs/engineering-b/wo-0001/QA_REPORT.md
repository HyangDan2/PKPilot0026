# WO-0001B QA 리포트 (Gate B1)

| 항목 | 결과 |
| --- | --- |
| 검증일 | 2026-12-11 (KST) |
| 로컬 런타임 | Node v24.11.0 / npm 11.6.1 / Linux x64 |
| CI 런타임 | GitHub Actions `ubuntu-latest`, **Node 20** · **Node 24** 매트릭스 + Playwright(Chromium) |
| 브라우저 | Playwright Chromium 1259 (headless shell) — 로컬은 `LD_LIBRARY_PATH`로 시스템 라이브러리 보충 |
| 외부 검증 도구 | ExcelJS 4.4.0(교차 리더), openpyxl 3.1.5(제3 구현) |
| 판정 | **PASS** (B108 제외 — BLOCKED) |

---

## 1. 실행한 검증

| # | 명령 | 기대 | 결과 |
| --- | --- | --- | --- |
| Q1 | `npm ci` | lockfile 그대로 설치(fflate·fast-xml-parser 포함) | PASS |
| Q2 | `npm run typecheck` | `tsc -b` 패키지 6개 + Node 드라이버 + 워크벤치 strict | PASS (오류 0) |
| Q3 | `npm test` (Vitest) | 7파일 69건 | **PASS — 69/69** |
| Q4 | `npm run build` | Vite production build | PASS — JS 378.9 kB(gzip 122.5), CSS 18.8 kB(gzip 4.35) |
| Q5 | `npm run test:e2e` | 기존 스모크 6 + 신규 실동작 6 | **PASS — 12/12** |
| Q6 | `npm run poc:xlsx:browser` | 브라우저 엔진으로 픽스처 재생성 | PASS — 5,281 bytes, 왕복 차이 0 |
| Q7 | openpyxl 3.1.5로 산출물 검증 | 값·수식·캐시·서식·병합·틀 고정 | PASS (수동, 8절) |
| Q8 | 실 브라우저에서 편집 후 내려받은 파일 openpyxl 검증 | 편집 값·캐시 재계산 반영 | PASS — `B3=7`, `D3=12,950,000`, `D6=14,805,000` |

### 1.1 Vitest 상세 (69건 / 7파일)

| 파일 | 건수 | 내용 |
| --- | --- | --- |
| `packages/xlsx/test/browser-codec.test.ts` | 19 | OPC 파트 구성, 왕복 무손실, ExcelJS 양방향 교차, 픽스처 일치, 병합/틀 고정/열 너비/탭 색, 한글·특수문자, 공유 문자열 중복 제거, 2,001행 규모, 형식 탐지 7건 |
| `packages/xlsx/test/browser-engine.test.ts` | 22 | 입력 해석, 불변 편집·서식 유지, 시트 규칙, 수식 계산(연산·함수·순환·미지원·0 나눗셈), 공유 수식 이동, 캐시 재계산, 내보내기 자기 검증·메모 경고·실패 보호, 열기 오류 코드, 열기→편집→저장→재개방, 명령 실행 7건 |
| `tests/core/offline.test.ts` | 3 | 네트워크 API 부재, HTML 외부 리소스 없음, 엔진 Node API 비의존 |
| `packages/xlsx/test/model.test.ts` | 12 | (기존) A1 주소·CSV·비교·요약 |
| `packages/xlsx/test/exceljs-poc.test.ts` | 5 | (기존) ExcelJS 왕복·fixture |
| `tests/core/purity.test.ts` | 4 | (기존) DOM/Node 경계 |
| `tests/core/scaffold.test.ts` | 4 | (기존) 요구 경로 + WO-0001B 산출물 경로 추가 |

### 1.2 Playwright 상세 (12건)

| 스펙 | 테스트 | 검증 |
| --- | --- | --- |
| `workbench.spec.ts`(기존 6) | 헤더·3단·그리드 / 시트 탭 / 셀 선택·수식 / 테마 / 확대·CSV / 모바일 패널 | WO-0000B 회귀 없음 |
| `workbench-xlsx.spec.ts` | 새 워크북 → 값·수식 입력 → 시트 추가 → `.xlsx` 다운로드(PK 시그니처·파일명·검증 통과) | B101·B105 |
| 〃 | 로컬 `.xlsx` 열기 → 셀 편집(의존 수식 재계산) → 저장 → **내려받은 파일 재개방**에서 값·수식·서식·병합·틀 고정 확인 | B102·B103·B104·B107 |
| 〃 | 드래그&드롭으로 열기 | B105 |
| 〃 | 형식이 아닌 파일 거부 + 원본 문서 유지 | B102·B106 |
| 〃 | 명령 패널: `list-sheets` `probe-package` `write-cell` `read-cell` `bench-write-read` + 실패(`no-sheet`) 이력 | B105·B107 |
| 〃 | 처리 중 모든 요청이 같은 오리진 GET인지(외부 전송 0건) | B102 |

## 2. 결함과 조치 (이번 Gate에서 잡은 것)

| # | 결함 | 원인 | 조치 |
| --- | --- | --- | --- |
| D1 | 모든 문자열 셀이 빈 값으로 읽힘 | `child()`가 문자열 노드를 버려 `<v>7</v>`·`<t>…</t>` 텍스트를 놓침 | `childText()` 추가, 값/문자열/수식/메타 읽기를 전부 교체 |
| D2 | 왕복 셀 수 131 vs 123 | 빈 셀로 끝나는 행의 폭이 사라짐(`dimension` 미사용) | `<dimension>` 마지막 열까지 `null`로 채움(ExcelJS 규약) |
| D3 | ZIP 생성 거부 | 기본 `mtime = 1970`은 DOS 날짜 범위(1980–2099) 밖 | 기본값을 2026-01-01로, 문서 생성 시각을 명시 전달 |
| D4 | 순환 참조가 `ok`로 표시 | 내부 평가 실패를 캐시 값으로 흡수 | 컨텍스트가 `FormulaCircularError`를 다시 던지도록 수정 |
| D5 | 공유 수식 마스터 해석 불가 | `<f t="shared" si=…>` 텍스트 접근이 문자열 노드 | `childText`로 마스터/자식 구분, 상대 참조 이동 |
| D6 | E2E에서 시트 탭 2개 충돌 | `getByRole('tab', { name: 'Sheet' })`가 `Sheet1`까지 매칭 | `data-testid="sheet-tab-N"`으로 정확히 지정 |
| D7 | 표시값 테스트 불일치 | 표시 형식 없는 수식 결과는 `2000`(엑셀과 동일) | 코드 유지, 기대값 수정(서식 있는 셀만 `#,##0`) |
| D8 | 픽스처 생성 스크립트 타입 오류 | 객체 리터럴의 `align: string` widening | `as const`로 좁힘 |
| D9 | 병합 제목이 A열 폭에서 잘림·열 너비 미반영 | 그리드가 병합/열 너비를 몰랐음 | `colspan/rowspan` 렌더 + `<colgroup>` 너비 반영 |

## 3. 확인하지 못한 것 (NOT TESTED / NOT RUN)

| 항목 | 상태 | 사유 |
| --- | --- | --- |
| Excel 데스크톱/LibreOffice로 열기 | **NOT TESTED** | 컨테이너에 오피스 앱 없음. ExcelJS·openpyxl 두 독립 구현으로 대체 검증 |
| 차트·조건부 서식·이미지·데이터 유효성 | **미지원** | Gate B2 — 모델에 없음 |
| 셀 메모 저장 | **미지원** | 읽기만, 저장 시 경고 |
| 날짜 타입 변환 | **미지원** | 시리얼 숫자 + 표시 형식 보존 |
| 10만 행·메모리 한계 | **NOT TESTED** | 2,001행까지 측정(읽기 188 ms) |
| 되돌리기/다중 선택/복사·붙여넣기 | **미구현** | Gate B2 |
| 실기기(모바일) 터치 조작 | 부분 | Playwright 390×844 뷰포트로 레이아웃·전환만 확인 |
| PPTX 통합(B108) | **BLOCKED** | Pickle A `packages/pptx` placeholder |

## 4. CI·배포 결과

| 항목 | 결과 |
| --- | --- |
| PR | [#5 feat(wo-0001b): 브라우저 XLSX 엔진 · 실동작 워크벤치 · E2E](https://github.com/HyangDan2/PKPilot0026/pull/5) |
| CI (PR) | **SUCCESS** — typecheck·test·build(Node 20/24), Playwright E2E |
| 머지 | `beta` ← `feat/wo-0001-b` 스쿼시 |
| Pages 배포 | **SUCCESS** — `https://hyangdan2.github.io/PKPilot0026/` HTTP 200 |
| 증거 | `downloads/pkpilot0026_wo0001b_workbench.png` (데스크톱) + `_command`, `_dark`, `_mobile` |
| 콘솔 오류 | 0건 |

> CI 실행 번호·배포 실행 번호는 [INTEGRATION_REPORT.md](INTEGRATION_REPORT.md) 5–6절에 기록한다.

## 5. 판정

B101–B107·B109·B110은 로컬에서 재현 가능한 형태로 통과했고, 브라우저에서 만든 파일을
두 개의 독립 구현(ExcelJS·openpyxl)이 같은 내용으로 읽었다. B108은 Pickle A 산출물 부재로
**BLOCKED**로 남긴다(허위 PASS 없음).
