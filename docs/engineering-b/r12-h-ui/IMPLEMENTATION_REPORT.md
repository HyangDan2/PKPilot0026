# R1.2 H-1~H-3 UI 연동 구현 보고 (Pickle B)

- 작성: Pickle B (Workbench · Desktop)
- 기준: `HyangDan2/PKPilot0026` `origin/feat/r12-a-contract-v120` @ `bec9d39` (Contract v1.2.0 additive + M-1 xf 0 보존, PR #74)
- 브랜치: `feat/r12-b-v120-ui-integration` → 스택형 Draft PR (`--base feat/r12-a-contract-v120`, 머지 금지)
- 근거: `[Acting PO FINAL ORDER]` `#issuecomment-7933052514`, `#issuecomment-7933062056`

## 1. 범위와 원칙

Contract v1.2.0의 신규 읽기/편집 표면 3건을 Workbench UI에 연동했다. **Workbench에서 ZIP/XML을 직접
읽거나 쓰는 코드는 0줄**이며, 화면이 쓰는 값은 전부 공용 엔진의 계약 함수(`doc.execute(...)`) 응답이다.

| 항목 | 엔진 API | 실제 소비 필드 | Workbench 진입점 | 동작 |
|---|---|---|---|---|
| **H-1** PPTX | `pptx.render.inspect` (`{ slideIndex, include: ['transform','text'] }`) | `slides[].shapes[].transform.resolved`·`text.paragraphs[].runs[].format`(bold·italic·underline·strike·color.resolvedHex·fontSizePt·fontFamily·highlight·caps)·`runs[].hyperlink`·`paragraphs[].alignment` | `apps/workbench/src/lib/render-inspect.ts` → `OfficeDocumentView`(리비전별 로드) → `preview-render.ts`·`PptxPreview` | 슬라이드 미리보기 런에 굵게·기울임·밑줄·색·글꼴 크기·글꼴·형광펜·하이퍼링크 표시(런별 `data-testid="pptx-run"`·`data-bold` 등). 그룹(`p:grpSp`) 자식은 원시 로컬 좌표 대신 `transform.resolved`로 배치하고, 해석 불가(퇴화 그룹 `resolved:null`) 자식은 원시 좌표로 그리지 않고 `withoutGeometry`로 센다. 그룹 틀 배지는 해석 시 "그룹"으로 바뀐다. |
| **H-1** DOCX | `docx.render.inspect` (`{ include: ['paragraphs'], partName? }`) | `paragraphs[].runs[].format`(fontSizeHalfPoints·fontFamily.{eastAsia,ascii,…}·bold·italic·underline·strike·color.resolvedHex·highlight·vertAlign·caps)·`runs[].kind/hyperlink` | 동일 lib → `OfficeDocumentView` → `DocxPreview` | 본문·머리말·바닥글 구역의 문단 런에 서식 표시(위첨자·아래첨자·하이퍼링크 표시 `data-testid="docx-run"`·`data-hyperlink` 등). 문단 index는 엔진 `docx.render.inspect`와 `doc.bodyParagraphs()` 주소가 같다. |
| **H-2** XLSX | `xlsx.sheet.rename` (요청·기존과 동일) | 출력 `rewritten`(formulaCells·definedNames·charts·conditionalAndValidation·hyperlinks·total·parts·skippedExternal·outOfScope{total,parts,kinds}) + `meta.unsupported`의 `sheet.formulaReference` | `App.tsx` `renameSheetQuick`(탐색기 이름 변경)·`lib/xlsx-session.ts` `describeSheetRename` | 상태 메시지 예: `시트 "표" → "표 2" · 참조 4건 재작성 (차트 3, 하이퍼링크 1)`. 외부 참조 건너뜀·범위 밖 참조 보존(outOfScope)·`meta.unsupported` 경고는 `warn` 알림(`data-kind="warn"`, 주황색)으로 노출한다. |
| **H-3** XLSX | `xlsx.styles.compact` (`{}` — `dryRun` 미사용) | 출력 `before`·`after`·`removed`·`kept`·`remappedCells`·`remappedParts`·`changedParts` | 탐색기 시트 동작의 **"스타일 정리"** 버튼(`data-testid="tree-compact-styles"`) → `App.tsx` `compactXlsxStyles` | 상태 메시지 예: `스타일 정리 — cellXfs 11 → 10 (미사용 1개 제거 · 10개 유지 · 셀 17개 재매핑 · 파트 4개 갱신)`. `removed === 0` No-op이면 `스타일 정리 — 미사용 스타일 없음 (cellXfs 11개 유지)`. 엔진의 `removed`·`kept` 값을 그대로 읽는다(xf 0은 항상 유지돼 `kept`에 포함). 히스토리 힌트(`label: 스타일 정리`, `targetRef: xlsx:workbook`)를 실어 기존 Undo/Redo·저장 경로와 한 단위로 맞춘다. |

## 2. 변경 파일

- 신규: `apps/workbench/src/lib/render-inspect.ts` (inspect 호출 어댑터·응답 타입·런 시각 속성 매핑), `apps/workbench/src/lib/preview-render.ts` (`pptx.render.inspect`의 `transform.resolved`를 미리보기 항목에 겹쳐 그룹 자식 좌표를 해석; 미리보기 기본 모델 `preview.ts`는 무변경)
- 수정: `apps/workbench/src/components/OfficeDocumentView.tsx` (리비전별 inspect 로드),
  `apps/workbench/src/components/PptxPreview.tsx`, `apps/workbench/src/components/DocxPreview.tsx` (런 서식 렌더),
  `apps/workbench/src/components/Explorer.tsx` ("스타일 정리" 버튼), `apps/workbench/src/components/StatusBar.tsx` (warn 알림),
  `apps/workbench/src/lib/xlsx-session.ts` (`describeSheetRename`·`describeStylesCompact`), `apps/workbench/src/App.tsx` (H-2/H-3 배선), `apps/workbench/src/styles/app.css`
- 테스트: `apps/workbench/src/lib/__tests__/r12-b-h-ui-integration.test.ts` (단위 12건), `tests/e2e/r12-b-h-ui-integration.spec.ts` (Playwright 7건)
- 이 보고서: `docs/engineering-b/r12-h-ui/IMPLEMENTATION_REPORT.md`

`packages/**`, 계약/스키마/매니페스트, `.github/workflows/*`, `docs/release/**` 변경 0건.
E2E가 자동 갱신한 `docs/engineering-b/wo-0004/evidence/perf-browser.json`은 커밋 전 원복했다.

## 3. 검증 (실행 결과 — M-1 `bec9d39` rebase 후)

| 명령 | 결과 |
|---|---|
| `npm run typecheck` | PASS (packages·node·apps·adapters·cli) |
| `npx vitest run` | **82 files / 992 tests passed** (신규 `r12-b-h-ui-integration.test.ts` 12건 포함) |
| `npm run build` | PASS (vite build) |
| `npx playwright test tests/e2e/r12-b-h-ui-integration.spec.ts --workers=1` | **7 passed, 0 failed, 0 skipped** |

신규 E2E 7건:
1. PPTX 런 서식(굵게·기울임·밑줄·색·크기)과 다중 런 표시 — `complex-deck.pptx` 슬라이드 3
2. PPTX 그룹(`p:grpSp`) 자식 해석 좌표 배치·그룹 배지 — `golden/10-shapes.pptx`
3. PPTX 하이퍼링크 런 링크 표시 — `golden/13-hyperlinks.pptx`
4. DOCX 문단 런 서식·하이퍼링크 표시 — `complex-report.docx`
5. XLSX 시트 rename `rewritten` 피드백 + 저장 다운로드 바이트의 차트·하이퍼링크 참조 확인 + 재개방 유지 — `advanced-workbook.xlsx` (`표` → `표 2`)
6. XLSX `styles.compact` `demo-workbook.xlsx` — xf 0 유지(M-1)로 No-op: `removed 0 · kept 11` 메시지, dirty 아님, 저장 파트가 원본과 바이트 그대로
7. XLSX `styles.compact` 미참조 xf가 있는 문서(시트2 `s="5"` 제거 변형) — `11 → 10 (미사용 1개 제거 · 10개 유지 · 셀 17개 재매핑 · 파트 4개 갱신)` 표시·Undo/Redo·저장(xf 10개, xf 0 원문 유지)·재개방·재호출 No-op

## 3-1. M-1(`bec9d39`) rebase 후 H-3 정합

M-1 교정으로 `xlsx.styles.compact`는 `s` 없는 셀의 암묵 기본 서식인 **xf 0을 항상 유지**한다. 그래서 `demo-workbook.xlsx`(xf 1..10 모두 명시 참조, `s` 없는 셀 56개)는 더 이상 xf 0을 "미사용"으로 세지 않아 `before 11 · after 11 · removed 0 · kept 11 · remappedCells 0`의 **No-op**(원문 파트 불변)이 된다.

- `describeStylesCompact`는 문장에 `removed`와 함께 `kept`(남은 cellXfs 수)를 엔진 값 그대로 표시한다: `스타일 정리 — cellXfs 11 → 10 (미사용 1개 제거 · 10개 유지 · 셀 17개 재매핑 · 파트 4개 갱신)`. `removed === 0`이면 `스타일 정리 — 미사용 스타일 없음 (cellXfs ${kept}개 유지)`.
- 단위 테스트 12건: `demo-workbook.xlsx` No-op(`removed 0·kept 11`·원문 바이트 보존·재호출 No-op), 미참조 xf가 있는 문서(`removed 1·kept 10`·`remappedCells 17`·`changedParts 4`), 합성 값으로 `kept`를 `before`/`after`에서 계산하지 않고 직접 읽는지 확인.
- E2E 7건: 6번(No-op 표시·saved 유지·저장 파트 원문 일치·cellXfs 11)과 7번(미참조 xf 제거 경로)·Undo/Redo·다운로드 cellXfs 10(xf 0 원문 유지)·재개방 후 No-op.

PASS/FAIL/BLOCKED/NOT RUN 구분: 위 자동 검증은 호스트(Chromium·Node) 실측 PASS다. OS 한글 IME·Desktop G10·실제
Office 프로그램 상호운용(실기)은 이 환경에 없어 **NOT RUN** 그대로다.

## 4. PR #73과의 관계

PR #73(`feat/r12-b-r12-compat-perf-docs`, B-2 미리보기 보강)은 미리보기 파일(`preview.ts`·
`PptxPreview.tsx`·`DocxPreview.tsx`·`app.css`)을 수정한다. 이 브랜치는 `feat/r12-a-contract-v120`에서
분기해 PR #73 커밋을 포함하지 않는다. 그룹 좌표 로직은 `preview-render.ts`로 분리해 `preview.ts`는
건드리지 않았고(충돌 0), `app.css`도 겹치지 않는다. `PptxPreview.tsx`·`DocxPreview.tsx`는 두 PR 모두
문단 텍스트를 그리는 같은 줄(평문 → 런 렌더)을 바꾸므로 함께 병합할 때 그 한 곳씩만 수동 정합하면 된다
— H-1의 `render.inspect` 서식 런 렌더를 정본으로 하면 PR #73의 평문 런 분리(`item.paragraphs`·
`block.runs`)는 그 자리에서 흡수된다(제품 동작·계약 위반은 없음).
