# R1.2 B-2 — 렌더링 충실도·서식 호환성 점검·교정 보고 (현 103함수 범위)

- 작성: 2026-12-22, Pickle B (Workbench 및 Desktop · `apps/workbench`, `tests/e2e`)
- 기준선: `beta@20a87724c59e85e514498d69ea4757793ae6d818` (Contract v1.1.0 `rc-frozen` 103함수, `releaseReady: false`)
- 브랜치: `feat/r12-b-r12-compat-perf-docs`
- 범위 원칙: **계약 v1.2.0 변경안 승인 대기 중**이므로 `packages/contracts`·`packages/core`·`packages/opc`·`packages/pptx`·`packages/docx`·`packages/xlsx`(계약 의존 신규 동작)·`apps/cli`·`adapters/mcp`·`docs/release`·`RELEASE_MANIFEST.json`·`CONTRACT_FREEZE*`·`.github/workflows/*`는 **변경 0건**이다. Draft PR `#71`(`feat/r12-b-m8-ui-e2e`)은 건드리지 않았다.

## 1. XLSX 승인 항목(현황 점검만 — 구현은 Contract v1.2.0 승인 후)

Acting PO 판정(`#issuecomment-7920907701`)의 B-2 XLSX 승인 항목은 Pickle A가 제출한 Contract v1.2.0 additive 변경안(`#issuecomment-7930648638`)에서 `xlsx.styles.compact` 신규 함수와 `xlsx.sheet.rename` 참조 재작성·`rewritten` 출력으로 계약 보강이 제안됐다. 승인 전 계약 의존 구현 금지 원칙에 따라 **본 브랜치에서는 구현하지 않았고**, 아래 현황·재현 결과만 남긴다.

### 1.1 `xlsx.sheet.rename` — 수식/참조 재작성 현황

- 현재 코드: `packages/xlsx/src/session.ts` `applySheetRename()`이 `scanSheetReferences()`로 옛 시트명 참조를 세고 **`sheet.formulaReference` (`action:'ignored'`)만 보고**한다. `packages/xlsx/src/browser/package.ts` `renameSheetInPackage()`는 `workbook.xml`의 시트 이름만 바꾸고, `renameSheet()`(`browser/edit.ts`)도 시트 이름만 바꾼다. 수식 셀 `<f>`, `definedNames`, 차트 `<c:f>`, 조건부 서식·유효성 `<formula>` 재작성은 없다.
- 재현(`beta@20a8772`):
  - `fixtures/xlsx/golden/07-chart-bar.xlsx`에서 `xlsx.sheet.rename {sheet:'데이터', name:'자료'}` 실행 →
    `ok:true`, `meta.unsupported` 중 `sheet.formulaReference` = **`action:'ignored'`, detail: "시트 이름 참조 3건(시트 수식 0, definedNames 0, 차트 3, 조건부·유효성 0)은 갱신하지 않았다 — #REF! 또는 미해결 참조가 될 수 있음(R1.2)"**.
  - 기존 테스트 `packages/xlsx/test/xlsx-structure-l1.test.ts` §`xlsx.sheet.rename`도 이 현재 동작(차트 파트 바이트 불변·보고)을 고정하고 있다.
- 기대(승인 후): 특수문자·공백 시트명의 따옴표 처리(`'새 이름'!A1`, 내부 `'` → `''`), 다른 시트 수식·`definedNames`·조건부 서식/유효성·차트 참조를 재작성하고, 가능한 참조 재작성 건수를 결과에 노출한다.
- 상태: **DEFERRED (Contract v1.2.0 승인 대기 — 본 PR 구현 보류)**.

### 1.2 미사용 `cellXfs` 정리 현황

- 현재 코드: `packages/xlsx/src/browser/styles-patch.ts` `StylesPatcher`는 **append-only**다. 기존 `<cellXfs>`를 유지하고 새 서식만 뒤에 덧붙이며, 어느 셀도 참조하지 않는 `cellXfs` 항목을 제거·재번호하는 경로가 없다.
- 재현(`beta@20a8772`, `fixtures/xlsx/browser-workbook.xlsx`):
  1. 초기 `xl/styles.xml` `cellXfs@count = 9`.
  2. `xlsx.range.style {sheet:'요약', range:'B3', style:{bold:true, fill:'#FFEEDD'}}` → `count = 10`.
  3. `xlsx.range.clear {sheet:'요약', range:'B3', what:'styles'}` → `count = 10` 그대로(추가된 xf가 미사용으로 남음).
- 골든 픽스처 18종을 스캔한 결과 미사용 인덱스는 기본 `0`번뿐이어서(기본 xf는 유지) 기존 픽스처를 정리 대상으로 삼을 수는 있으나, 편집 중 생긴 미사용 xf 정리·재번호·사용 중 서식 100% 보존 불변식 검증은 별도 함수(`xlsx.styles.compact` 계약 제안)로 승인 후 구현해야 한다.
- 상태: **DEFERRED (Contract v1.2.0 승인 대기 — 본 PR 구현 보류)**.

## 2. Workbench 렌더링·미리보기 충실도 (구현 완료)

현재 103함수가 노출하는 데이터 범위 안에서 아래를 교정했다. 엔진 내부 패키지 import 또는 UI 우회(ZIP/XML 직접 수정)는 추가하지 않았다.

| 영역 | 점검 결과(교정 전) | 교정 | 근거 |
| --- | --- | --- | --- |
| DOCX 문단 스타일 | 엔진 `paragraphs()`는 `style`(Heading1·Callout 등)을 주지만 어댑터 `OfficeParagraphView`가 버려 화면이 전부 같은 문단 모양이었다. | `OfficeParagraphView.style`를 전달하고 `DocxPreview`가 `data-style` + 스타일별 CSS(Title·Heading1~4·ListParagraph·Callout)로 표시. | `apps/workbench/src/lib/office.ts`, `preview.ts`, `components/DocxPreview.tsx`, `styles/app.css` |
| DOCX 다중 런 | 문단을 평문 하나로 합쳐 런 경계가 사라졌다. | `DocxBlock.paragraph.runs`에 엔진 런 경계를 보존(표 뒤 인덱스 어긋남은 비표 런 그룹을 등장 순서로 매칭)하고 각 런을 `.docx-run` `span[data-testid="docx-run"]`으로 그림. | `preview.ts`, `DocxPreview.tsx` |
| DOCX 표 | 셀 안 여러 문단을 구분 없이 이어 붙였다. | `run.paragraphIndex`별로 문단을 모아 `\n`으로 잇고 `.docx-table td { white-space: pre-wrap }`로 표시. | `preview.ts`, `styles/app.css` |
| PPTX 다중 런 | `SlideItem.text` 평문만 있어 문단 안 런 경계가 사라졌다. | `SlideItem.paragraphs[].runs`에 런 경계를 보존하고 `PptxPreview`가 `.slide__run` `span[data-testid="pptx-run"]`으로 그림. | `preview.ts`, `components/PptxPreview.tsx` |
| PPTX 표 | 셀에 문단이 여럿이면 그대로 붙었고(공백 없음), 표 셀에 행·열 데이터 속성이 없었다. | `tableForRuns`가 셀별 `paragraphIndex` 순으로 `\n` 결합, `<td data-row data-col>`와 `white-space: pre-wrap` 추가. | `preview.ts`, `PptxPreview.tsx`, `styles/app.css` |
| XLSX 서식 | `underline`은 `<td>`에만 걸어 내부 `button` 글자에 시각적으로 전달되지 않을 수 있었다. | 셀 내부 `<span>`에도 `text-decoration: underline`을 적용(굵게·기울임·색·채움은 기존 `td` 상속 유지). | `components/Preview.tsx` |
| XLSX 확대/축소 | 열 너비는 `zoom`을 따르는데 행 높이(`--row-h`)는 고정 px라 확대 시 행 간격이 어긋났다. | `rowHeight = (dense ? 20 : 26) × zoom/100`(최소 12px)로 가상화 창 계산과 CSS 행 높이를 같은 값으로 맞춤. | `components/Preview.tsx` |

### 2.1 현재 103함수 범위의 한계(엔진 인계 목록 — UI 우회 없음)

| # | 영역 | 재현 조건 | 기대 | 실제(현재 103함수) | 처리 |
| --- | --- | --- | --- | --- | --- |
| H-1 | PPTX/DOCX 런 서식 | `fixtures/pptx/complex-deck.pptx` 슬라이드 3 도형 3·4(다중 런), `fixtures/docx/complex-report.docx` 문단 1(굵게·기울임·색·하이퍼링크 런) | 런별 글꼴·크기·굵게·기울임·밑줄·색 반영 | 엔진 `PptxRunView`/`DocxRunView`는 `text`·인덱스·`cell`만 노출(서식 필드 없음). `docx.paragraph.list`는 문단 `style`만 노출 | **계약 v1.2.0 `pptx.render.inspect`·`docx.render.inspect` 제안 대기**. UI는 서식을 꾸며내지 않고 런 경계·문단 스타일까지만 표시 |
| H-2 | XLSX `sheet.rename` 참조 재작성 | §1.1 재현 | 다른 시트 수식·definedNames·차트·조건부 서식 참조 재작성 | `action:'ignored'` 보고만 | **Contract v1.2.0 승인 대기 — 본 PR 보류** |
| H-3 | XLSX 미사용 `cellXfs` 정리 | §1.2 재현 | 미사용 xf 제거·재번호·서식 보존 불변식 | append-only, 미사용 xf 잔존 | **Contract v1.2.0 승인 대기 — 본 PR 보류** |

## 3. 반응형·라운드트립 E2E 보강 (구현 완료)

- `tests/e2e/wo-0004b-responsive.spec.ts`
  - 뷰포트 6종: `mobile-360x740`, `mobile-390x844`, `tablet-768x1024`, `laptop-1024x768`, `desktop-1440x900`, `wide-1920x1080` × 라이트/다크.
  - 빈 화면·XLSX(`advanced-workbook.xlsx`)·PPTX(`complex-deck.pptx`)·DOCX(`complex-report.docx`)에서 `documentElement.scrollWidth - clientWidth = 0px`, 넘침 후보 요소(offscreen offenders) 0.
  - 툴바·헤더·상태바·탐색기(모바일 드로어 포함)와 검사기 드로어를 연 상태에서도 가로 넘침 0px, 뷰포트 밖 이탈 없음.
  - 모바일 주요 흐름(대형 시트 열기 → 셀 편집 → 명령 패널 → 내보내기 검증) 지속 확인.
- `tests/e2e/r12-b-preview-roundtrip.spec.ts` (신규, 일반 사용자 모드)
  - XLSX: `A1:D1` 병합 `colSpan=4`/슬레이브 미렌더, A2 헤더 굵게·흰색·보라 채움·가운데 정렬, A1 가운데 정렬, D3 수식 결과 `3,700,000`; B3 편집 → D3 재계산 `7,400,000` → 저장 → 재개방에서 값·병합·서식 보존. `03-styles.xlsx`에서 A2 기울임·밑줄·색(`rgb(192,0,0)`)의 내부 span 밑줄 확인.
  - DOCX: `Heading1`·`Callout` `data-style`과 시각 스타일, 다중 런 문단 1의 런 span 개수·텍스트 합 일치, 표 5×3 내용; 문단 2 편집 → 저장 → 재개방에서 편집 내용·스타일·런 경계·표 보존.
  - PPTX: 슬라이드 3 도형 3(5런)·도형 4(3런)의 런 span, 슬라이드 2 표 5×3; 제목 편집 → 저장 → 재개방에서 제목·다중 런·표 보존.
- 단위 테스트: `apps/workbench/src/lib/__tests__/r12-b-preview.test.ts` — DOCX 문단 스타일·런 경계·표, PPTX 문단별 런 경계·표 셀 그리드.

## 4. 검증(이 브랜치 최종 실행은 PR 본문·최종 보고 참조)

- `npm run typecheck` PASS (exit 0)
- `npx vitest run` PASS — **77 files / 945 tests** (기준선 943 + 신규 미리보기 모델 2), 실패·건너뜀 0
- `npm run build` PASS (`vite build` exit 0)
- `npx playwright test` PASS — **208 passed, 9 skipped** (신규 `r12-b-preview-roundtrip.spec.ts` 4 + 반응형 6뷰포트 확장 12; `r12-perf.spec.ts` 9건은 `R12_PERF=1` 게이트로 일반 실행에서는 skip, 별도 실측은 B-3 보고서). 실패 0.
- `git diff --name-only origin/beta...HEAD` — 금지 경로(`packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/mcp`, `docs/release`, `RELEASE_MANIFEST.json`, `CONTRACT_FREEZE*`, `.github/workflows/*`) 변경 0건.
- `releaseReady: false`, `B4` PASS 미승격, OS 한글 IME `NOT RUN`, Desktop `G10` `NOT RUN`, `m-6` R2.0 전 이월 유지.
