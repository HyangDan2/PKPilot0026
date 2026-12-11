# QA REPORT — WO-0002B (Gate B2)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle B |
| 브랜치 | `feat/wo-0002-b` (기준 `beta` `6de8789`) |
| 환경 | Node **20.19.5** (로컬·CI 매트릭스 20/24), npm 10.8.2 |
| 브라우저 | Playwright Chromium 1259(headless shell). 컨테이너에 `libnspr4`·`libnss3`·X 라이브러리가 없어 Debian `.deb`를 작업 폴더에 풀어 `LD_LIBRARY_PATH`로 보충했다(저장소·CI 무관) |
| 오라클 | `ooxml-validate@0.0.5` (Open XML SDK), Node 24 권장 — 이 환경 Node 20에서도 동작 확인 |

---

## 1. Gate 명령 결과

| # | 명령 | 결과 | 상세 |
| --- | --- | --- | --- |
| Q1 | `npm ci` | **PASS** | 클린 설치(A 4종 + B 의존성) |
| Q2 | `npm run typecheck` | **PASS** | packages · node driver · workbench |
| Q3 | `npm test` (Vitest) | **PASS** | **341/341** · 33 파일 (A 298 + B 신규 43) |
| Q4 | `npm run build` | **PASS** | Vite production build (지연 청크 유지) |
| Q5 | `npm run qa:ooxml` | **PASS** | 긍정 **8** · 부정 1 |
| Q6 | `npm run test:e2e` | **PASS** | **32/32** (기존 18 + B2 신규 14) |
| Q7 | Pages 배포 HTTP 200 | PR 머지 후 기록 (아래 5절) | |

### 1.1 `npm test` 내역 (신규분)

| 파일 | 건수 | 내용 |
| --- | --- | --- |
| `packages/xlsx/test/range.test.ts` | 16 | 범위 표기·읽기·쓰기·지우기·서식 패치·병합/해제·행렬 파서 |
| `packages/xlsx/test/package-preservation.test.ts` | 12 | 시트 추가/복제/삭제/이름변경, 셀·서식·병합·수식 저장, 보존 바이트, 구조 불일치 거부 |
| `packages/xlsx/test/styles-patch.test.ts` | 6 | 기존 xf 재사용·새 xf 추가·테두리 xf 제외·표시형식 id·styles.xml 부재 |
| `packages/xlsx/test/command-b2.test.ts` | 9 | 명령 사양·미지원 명령·수식 계약·범위/서식/병합·시트 구조 서술자 |

### 1.2 `qa:ooxml` 상세

```
✓ 브라우저 엔진 산출물(픽스처): valid
✓ 브라우저 엔진 생성(데모): valid
✓ 세션 편집 후 내보내기: valid
✓ 패키지 증분 저장(시트 추가): valid   ← WO-0002B 신규 경로
✓ PPTX 기본 덱 (A 픽스처): valid
✓ PPTX 복합 덱 (A 픽스처): valid
✓ DOCX 기본 문서 (A 픽스처): valid
✓ DOCX 복합 문서 (A 픽스처): valid
✓ 부정 통제 — [Content_Types].xml 제거: invalid (기대: invalid)
```

### 1.3 E2E (Playwright, 32건)

기존 18건(WO-0000B/0001B)은 DOM 재구성에 맞춰 `office-view` → `pane-preview` 셀렉터만 갱신했고
검증 의미는 그대로다. 신규 `tests/e2e/workbench-b2.spec.ts` 14건:

| # | 테스트 | 확인 |
| --- | --- | --- |
| 1 | Shift 클릭 범위 + 굵게·채움 | `B3:C4` 범위 표시, 서식 적용, 검사기 반영 |
| 2 | 셀 병합/해제 | 병합 후 탐색기에 `A8:B8` 노드, 해제 알림 |
| 3 | 병합 겹침 오류 | 기존 병합과 겹치면 `겹` 오류 알림 |
| 4 | 시트 추가·복제·이름변경·삭제 | 탭 2/3/이름/삭제 반영 |
| 5 | 시트 추가 저장 | `export-verified` 통과 + `원본 바이트 보존` 표시, 재개방에서 원본 시트 값·병합 유지 |
| 6 | 탐색기 계층 | Workbook → Sheet → Range, 검사기 `사용 범위` |
| 7 | PPTX 탐색기·참조 | Slide → Shape, `pkref1:pptx:slide` 표시 |
| 8 | 미지원 명령 | `edit-chart` 선택 시 `미지원` + 실행 비활성 |
| 9 | read-range 명령 | 결과 JSON에 `address: A2:C3`·`cells` |
| 10 | PPTX 명령 패널 | `data-format=pptx`, `add-slide`만 노출 |
| 11 | PPTX 슬라이드 추가·삭제 | 6번째 슬라이드 생성 후 삭제 |
| 12 | PPTX 도형 위치 변경 | `shape.setGeometry` → 저장 → 재개방 |
| 13 | DOCX 문단 삽입 | `docx.paragraph.insert` → 저장 → 재개방에서 텍스트 확인 |
| 14 | Undo/Redo 상태 | 버튼 비활성 + `대기` 칩 |

---

## 2. 수용 기준 대조

| 기준 | 결과 | 근거 |
| --- | --- | --- |
| B201 범위 읽기/쓰기 | PASS | 단위 16 · E2E 1·9 · `read-range`/`write-range`/`clear-range` |
| B202 실제 시트 파트·관계·바이트 보존 | PASS | 단위 12 · E2E 4·5 · 오라클 `패키지 증분 저장` valid |
| B203 서식·표시형식 라운드트립 | PASS | 단위 6 + `package-preservation` 서식/표시형식 재개방 |
| B204 수식·병합 (계약 준수) | PASS | 수식 계약 테스트 + 병합 단위·E2E 2·3 |
| B205 3형식 탐색기 | PASS | E2E 6·7 |
| B206 공통 검사기·실제 Capability | PASS | 모든 E2E에서 검사기 카드, 미지원 표시 |
| B207 형식 인식 명령·미지원 표시 | PASS | E2E 8·10 |
| B208 DOCX 엔진 통합 | PASS | E2E 11·12·13, `execute()` 28함수 노출 |
| B209 Undo/Redo 정직한 상태 | 준비 완료 | 버튼·상태 칩, Gate BLOCKED 표기 |
| 검증·배포 | PASS(배포는 5절) | Q1~Q6 |

---

## 3. 결함 발견·수정 기록 (E2E가 잡은 것)

| 발견 | 원인 | 수정 |
| --- | --- | --- |
| 명령 패널 실행 버튼이 상태바에 가려 클릭 불가 | 새 `RangeBar`가 `.app` 그리드 행을 하나 밀어 명령 패널이 상태바 행에 배치 | `.app` 6행 그리드 + 컴포넌트별 `grid-row` 고정 |
| PPTX 슬라이드 추가 후 탭이 늘지 않음 | `OfficeDocumentView`가 `useMemo([doc])`로 그룹을 캐시 | 캐시 제거 + `officeTick` 의존성 추가 |
| Shift 클릭이 앵커를 리셋 | `onMouseDown`이 먼저 앵커를 옮김 | Shift면 mousedown 무시 |
| 검사기 값이 서식 없이 표시(`55470000`) | 새 검사기가 `cellText` 원값 사용 | `formulaDisplay`(표시 형식·계산) 사용 |

---

## 4. 하지 않은 것 / 검증 못 한 것

- **실제 Excel/PowerPoint/Word 재열기**: 환경에 Office가 없다. Open XML SDK 스키마 오라클로 대체했고
  PASS로 간주하지 않는다.
- **렌더 프리뷰 대조**: pptx-preview/docx-preview 미도입.
- **Node 24 매트릭스 로컬 실행**: CI에서 확인한다(로컬은 Node 20).
- **대용량(수만 행) 범위 서식 성능**: 단위 테스트는 2,000행 왕복(기존)까지만 확인했다.

---

## 5. 배포 검증

| 항목 | 값 |
| --- | --- |
| PR | [#13](https://github.com/HyangDan2/PKPilot0026/pull/13) — base `beta` |
| CI (PR) | **SUCCESS** — Node 20(33s)·Node 24(40s)·Playwright smoke(1m0s), [run 48818083870](https://github.com/HyangDan2/PKPilot0026/actions/runs/48818083870) |
| Schema oracle (PR) | **SUCCESS** — [run 48818083862](https://github.com/HyangDan2/PKPilot0026/actions/runs/48818083862) |
| 스쿼시 머지 | `beta` = **`e8bd8c1`** |
| Pages 배포 | **SUCCESS** — [run 48818697943](https://github.com/HyangDan2/PKPilot0026/actions/runs/48818697943) |
| 라이브 | `https://hyangdan2.github.io/PKPilot0026/` **HTTP 200** |
| 스크린샷 | `downloads/pkpilot0026_wo0002b_workbench.png` |

### 5.1 라이브 실동작 (`scripts/live-shot-b2.mjs`)

배포된 Pages에서 실제 `fixtures/xlsx/browser-workbook.xlsx`를 열고 범위 서식 → 저장 → 명령 실행을
수행한 결과:

- 헤더: `WO-0002B · 시트 2 · 수식 4 · browser-workbook.xlsx`
- 저장 후 검증 카드: `원본 바이트 보존 1개 파트 · 다시 쓴 파트 1개 · styles.xml 증분`
  (내용이 바뀐 `요약` 시트만 재작성, `메모` 시트는 원본 바이트 보존)
- `read-range` 명령: `요약!A2:C3` 결과 JSON 정상
- 콘솔 오류 **0건**
