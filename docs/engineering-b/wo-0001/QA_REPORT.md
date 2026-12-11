# WO-0001B QA 리포트 (Gate B1)

| 항목 | 결과 |
| --- | --- |
| 검증일 | 2026-12-11 (KST) |
| 로컬 런타임 | Node v24.11.0 / npm 11.6.1 / Linux x64 |
| CI 런타임 | GitHub Actions `ubuntu-latest`, **Node 20·24** 매트릭스 + Playwright(Chromium) + **ooxml oracle(Node 24)** |
| 브라우저 | Playwright Chromium 1259 (headless shell) — 로컬은 `LD_LIBRARY_PATH`로 시스템 라이브러리 보충 |
| 외부 검증 | ExcelJS 4.4.0(교차 리더) · openpyxl 3.1.5(제3 구현) · **Open XML SDK 3.5.1**(스키마) |
| 판정 | **PASS** (B101–B110) |

---

## 1. 실행한 검증

| # | 명령 | 기대 | 결과 |
| --- | --- | --- | --- |
| Q1 | `npm ci` | A 의존성 4종 + B 의존성으로 클린 설치 | PASS |
| Q2 | `npm run typecheck` | 패키지 6개(계약·core·opc·pptx·docx·xlsx) + Node 드라이버 + 워크벤치 strict | PASS (오류 0) |
| Q3 | `npm test` (Vitest) | 23파일 210건 | **PASS — 210/210** |
| Q4 | `npm run build` | Vite production build(지연 청크 분리) | PASS — 초기 JS 396.8 kB(gzip 128.2) |
| Q5 | `npm run test:e2e` | 스모크 6 + XLSX 실동작 6 + PPTX/DOCX 6 | **PASS — 18/18** |
| Q6 | `npm run poc:xlsx:browser` | 브라우저 엔진으로 픽스처 재생성 | PASS — 5,281 bytes, 왕복 차이 0 |
| Q7 | `npm run qa:ooxml` | 긍정 3 · 부정 1 | **PASS — valid 3 / invalid 1** |
| Q8 | openpyxl 3.1.5(제3 구현) | 값·수식·캐시·서식·병합·틀 고정 | PASS (수동) |
| Q9 | 실 브라우저에서 편집 → 다운로드 → openpyxl | 편집 값·캐시 재계산 반영 | PASS — `B3=7`, `D3=12,950,000`, `D6=14,805,000` |

### 1.1 Vitest 상세 (210건 / 23파일)

B 몫 **87건**:

| 파일 | 건수 | 내용 |
| --- | --- | --- |
| `packages/xlsx/test/session.test.ts` | 18 | 계약 세션: 정체성/리비전/인벤토리, 태그드 CellValue 범위 읽기, 파트 보존(테마), 멱등, CC-02/05/06, 취소 신호, PartStore 경계 |
| `packages/xlsx/test/browser-engine.test.ts` | 22 | 입력 해석·불변 편집·시트 규칙, 수식 계산(연산·함수·순환·미지원), 내보내기 자기 검증·실패 보호, 명령 실행 7건 |
| `packages/xlsx/test/browser-codec.test.ts` | 19 | OPC 파트, 왕복 무손실, ExcelJS 양방향 교차, 픽스처 일치, 병합/틀 고정/너비/탭 색, 한글·특수문자, 공유 문자열, 2,001행, 형식 탐지 7건 |
| `packages/xlsx/test/model.test.ts` | 12 | A1 주소·CSV·비교·요약 |
| `packages/xlsx/test/exceljs-poc.test.ts` | 5 | ExcelJS 왕복·fixture |
| `tests/core/offline.test.ts` | 3 | 네트워크 API 부재·외부 리소스·엔진 Node 비의존 |
| `tests/core/purity.test.ts` | 4 | DOM/Node 경계 |
| `tests/core/scaffold.test.ts` | 4 | 요구 경로(WO-0001B 산출물 포함) |

A 몫 123건: `tests/core/{contract,cli}.test.ts`, `packages/core/test/*`, `packages/opc/test/*`, `packages/pptx/test/*`, `packages/docx/test/*` — A1 병합분 포함, 회귀 없음.

### 1.2 Playwright 상세 (18건)

| 스펙 | 테스트 | 검증 |
| --- | --- | --- |
| `workbench.spec.ts`(6) | 헤더·3단·그리드 / 시트 탭 / 셀 선택 / 테마 / 확대·CSV / 모바일 | WO-0000B 회귀 없음 |
| `workbench-xlsx.spec.ts`(6) | 새 워크북→입력→저장 / 열기→편집→저장→**재개방** / 드롭 / 형식 거부 / 명령 패널 / 외부 요청 0건 | B101–B107 |
| `workbench-office.spec.ts`(6) | PPTX 인벤토리(슬라이드·도형 트리·객체) / 런 편집→저장→재개방 / **변경 없는 저장 = 원본 SHA-256 동일** / 새 PPTX / DOCX 편집 / 외부 요청 0건 | B108 |

## 2. 결함과 조치

| # | 결함 | 원인 | 조치 |
| --- | --- | --- | --- |
| D1 | 모든 문자열 셀이 빈 값 | `child()`가 문자열 노드를 버려 `<v>`/`<t>` 텍스트를 놓침 | `childText()` 도입, 값·문자열·수식·메타 읽기 교체 |
| D2 | 왕복 셀 수 131 vs 123 | 빈 셀로 끝나는 행의 폭 손실 | `<dimension>` 마지막 열까지 `null` 채움 |
| D3 | ZIP 생성 거부 | 기본 `mtime=1970`은 DOS 범위(1980–2099) 밖 | 기본값 2026-01-01 + 문서 생성 시각 전달 |
| D4 | 순환 참조가 `ok`로 표시 | 내부 실패를 캐시 값으로 흡수 | 컨텍스트가 `FormulaCircularError` 재던짐 |
| D5 | 공유 수식 마스터 해석 불가 | 문자열 노드 접근 | `childText` + 상대 참조 이동 |
| D6 | 병합 제목 잘림·열 너비 미반영 | 그리드가 병합/너비를 몰랐음 | `colspan/rowSpan` + `<colgroup>` 너비 |
| D7 | **스키마 위반(SDK)** — `CT_Font` 자식 순서 | `b → color → sz → name → family`로 직렬화 | 오라클이 검출 → `b·i·u → sz → color → name → family`로 수정, **전 산출물 valid** |
| D8 | PPTX 그룹 전환 시 이전 런 행이 남음 | 런 표 재조정 시 키 충돌(입력 포커스 유지) | `<tbody key={groupIndex}>`로 그룹 단위 재마운트 |
| D9 | PPTX 첫 렌더 실패(`0번 슬라이드가 없다`) | A 엔진 슬라이드 인덱스는 1-기반 | 그룹 인덱스를 `groups()[0].index`로 초기화 |
| D10 | 세션 meta의 `revisionBefore`가 자기 자신 | 성공 후 `#current`를 이미 갱신한 뒤 meta 생성 | `before` 리비전을 명시 전달 |
| D11 | `number` 값 요청이 INVALID_REQUEST | 계약 검증기가 `type` 없는 스키마를 거부 | `CellValue` 스키마를 object+kind로 두고 값 타입은 엔진이 판정(`INVALID_REQUEST`/`UNSUPPORTED_VALUE`) |
| D12 | E2E가 입력값을 못 봄 | `<input value>`는 `toContainText`에 안 잡힘 | `toHaveValue`로 검증 |

## 3. 확인하지 못한 것 (NOT TESTED / NOT RUN)

| 항목 | 상태 | 사유 |
| --- | --- | --- |
| Excel 데스크톱/LibreOffice로 열기 | **NOT TESTED** | 컨테이너에 오피스 앱 없음. Open XML SDK 스키마 + ExcelJS·openpyxl로 대체 |
| PPTX/DOCX 실물 렌더(PowerPoint/LibreOffice) | **NOT TESTED** | A 리포트와 동일 — 렌더 프리뷰는 Gate B2 |
| XLSX 시트 파트 내 조건부 서식·데이터 유효성 보존 | **미지원** | 모델에 없음 — 편집한 시트 파트에서 사라질 수 있고 `meta.unsupported`로 보고 |
| 차트·이미지·테마·customXml 보존 | **파트 단위 보존 확인** | 테마 파트는 단위 테스트로 바이트 동일 확인 |
| 10만 행·메모리 한계 | **NOT TESTED** | 2,001행까지 측정(읽기 188 ms) |
| 되돌리기·복사/붙여넣기·다중 선택 | **미구현** | Gate B2 |
| 실기기 터치 조작 | 부분 | 390×844 뷰포트 레이아웃만 확인 |
| 오라클 바이너리 provenance(Sigstore) | **UNVERIFIED** | CI에서 gh 인증 없이 확인 불가 → 체크섬만 신뢰(`OOXML_VALIDATE_SKIP_ATTESTATION=1`) |

## 4. CI·배포 결과

| 항목 | 결과 |
| --- | --- |
| PR | [#8](https://github.com/HyangDan2/PKPilot0026/pull/8) |
| CI (PR) | **SUCCESS** — Node 20(33s)·Node 24(38s)·Playwright(44s), [run 48804005736](https://github.com/HyangDan2/PKPilot0026/actions/runs/48804005736) |
| ooxml 잡 | **SUCCESS** — 12s, [run 48804006348](https://github.com/HyangDan2/PKPilot0026/actions/runs/48804006348) |
| 머지 | `beta` ← `feat/wo-0001-b` 스쿼시 `44fc8bb`(#8) → 정리 `98499b0`(#9) |
| Pages 배포 | **SUCCESS** — [48804636206](https://github.com/HyangDan2/PKPilot0026/actions/runs/48804636206) · [48805456611](https://github.com/HyangDan2/PKPilot0026/actions/runs/48805456611), 라이브 **HTTP 200** |
| 라이브 확인 | XLSX 수식 계산(Gate B1 전 항목 PASS·B108 포함), `probe-package` 65 ms/12파트, **새 PPTX 생성 → 도형 트리·런 편집 화면**(객체 9) |
| 증거 스크린샷 | `downloads/pkpilot0026_wo0001b_workbench.png` (+`_command`, `_office`, `_dark`, `_mobile`) |

> 실행 번호·라이브 검증 상세는 [INTEGRATION_REPORT.md](INTEGRATION_REPORT.md) 5–6절.

## 5. 판정

B101–B110 모두 로컬에서 재현 가능한 형태로 통과했다. 특히
(1) 브라우저에서 만든 파일을 **Open XML SDK가 스키마 valid로 판정**했고,
(2) ExcelJS·openpyxl 두 독립 구현이 같은 모델로 읽었으며,
(3) PPTX는 변경 없는 저장이 **입력 바이트와 SHA-256 동일**임을 E2E로 확인했다.
남은 미검증 항목(실물 오피스 렌더, 대용량)은 Gate B2로 넘긴다.
