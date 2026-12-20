# R1.1 Pickle B 비의존 작업 보고 (Q11/D3 · Q12/D4 · Q7/X3/X4)

- 기준: `beta` `d0feb1b186cbf23482caf620467a84bd55ca5ca9`
- 소유 범위: `apps/workbench/`, `tests/e2e/`, `docs/engineering-b/` (신규 단위 테스트 등록을 위해 루트 `vitest.config.ts`의 `include` 한 줄 추가)
- 계약·엔진 패키지(`packages/{contracts,core,opc,pptx,docx,xlsx}`)와 `SnapshotHistory`, 기존 77함수, Contract v1.0.0은 변경하지 않았다. 신규 XLSX 직접 모델 호출도 없다.

## 1. Q11 / D3 — 트랜잭션 중 저장 배지 오표시

**원인**
- `applyOfficeEdit`이 `*.transaction.apply` 반환값(`TransactionApplyValue` 래퍼: `result`는 안쪽 함수의 값)을
  `ExecutionResult`처럼 읽었다(`nested.ok`). 실제 편집이 성공했는데도 실패로 오인해 `result.error.code`에서
  예외가 났고, 호출부의 dirty 갱신(`setOfficeDirty(true)`)이 건너뛰어져 미리보기에는 편집이 반영됐는데도
  배지가 "저장됨"으로 남았다.
- dirty를 명령마다 수동 플래그로 켜고 껐다. abort·undo가 시작/이전 스냅샷으로 돌아가도 `true`로 남았고,
  같은 텍스트 편집(변경 파트 0)도 `true`가 됐다.

**수정**
- `apps/workbench/src/lib/office-edit.ts`: 트랜잭션 래퍼를 정확히 `ExecutionResult`로 복원한다
  (`value: value.result`, `meta.changedParts/revisionAfter`는 래퍼 값 사용).
- `apps/workbench/src/lib/save-state.ts` + `App.tsx`: 배지를 "현재 문서가 마지막 저장본과 같은가"로 계산한다.
  - 열기/저장 성공 시점의 `revision` + 파트 내용 지문(`contentDigest`)을 저장 표식으로 남긴다.
  - 엔진 리비전은 ZIP 컨테이너 바이트 해시라, abort·undo 직후(파트 내용은 저장본 그대로인데 엔진이
    재직렬화를 거쳐 바이트만 달라진 경우) 리비전이 달라진다. 그래서 리비전이 다르더라도 파트 다이제스트
    목록이 같으면 같은 내용으로 판정한다(`OfficeDocument.contentDigest()`, `office.ts`).
  - `App.tsx`의 수동 `setOfficeDirty(...)` 호출을 제거했다.
- `tests/e2e/wo-ui-0001-p0.spec.ts`의 "활성 Transaction 중에는 저장·새 문서가 막힌다"는 편집 없이 abort한
  뒤에도 Dirty가 남는 옛 동작(위 버그)을 전제했다. 미저장 편집을 먼저 만든 뒤 트랜잭션을 걸도록 고쳐
  테스트 의도(활성 트랜잭션 차단 + 정리 후 가드)는 그대로 두고 Q11 판정과 맞췄다.

## 2. Q12 / D4 — 미선택 Inspector 오표시

**원인**
- 선택 노드가 없을 때 App이 `{format:'docx', kind:'slide'}`를 `InspectTarget`으로 캐스팅해 넘겼고,
  `docxModel`은 `partName: ''`을 '이미지' 분기로 떨어뜨려 "이미지 · 파트(빈 값) · 편집 지원하지 않음"을
  표시했다. PPTX도 같은 경로에서 `paragraph/run`이 `undefined`인 가짜 런 모델(NaN)이 나왔다.

**수정**
- `apps/workbench/src/lib/inspect.ts`: `emptyInspectorModel(format)`(제목 "선택 없음", 행·태그 없음)과
  `inspectorModelForSelection()` 추가. DOCX는 빈 `partName`을 '이미지'로 그리지 않는다. 시트가 없는
  XLSX도 "선택 없음"이다(그리드에 선택 셀이 있는 XLSX는 실제 선택 셀을 그대로 보여 준다).
- `apps/workbench/src/components/Inspector.tsx`: `empty` 모델이면 "선택 객체" 카드에 `선택 없음`만 렌더한다.
- `App.tsx`: 슬라이드/구역 탭 클릭은 실제 슬라이드·파트 선택으로 기록하고, 열기 직후처럼 아무것도 고르지
  않은 상태는 "선택 없음"이다.

## 3. Q7 / X3·X4 — 한글 IME 조합 가드

- `apps/workbench/src/lib/composition.ts`(순수 상태 기계) + `use-ime-guard.ts`(React 훅):
  `isComposing || keyCode === 229`, `compositionstart` ~ `compositionend`, 그리고 조합 종료 직후 같은
  태스크의 키다운 1회를 양보한다. blur 커밋 가드(`canCommitOnBlur`)를 제공한다.
- `shortcuts.ts`: 조합 중에는 모든 엔진 단축키(`Ctrl/⌘+S/Z/B/...`)를 양보한다(Duet X4).
  contenteditable 변형(`""`, `plaintext-only`)도 입력 대상으로 인식한다.
- `App.tsx`: 창 전체 `compositionstart/end` 추적. 조합 중 Esc(드로어 닫기)·단축키 핸들러를 멈추고,
  엔진 단축키 조합이면 브라우저 기본 동작(입력 undo 등)도 막는다.
- 적용 입력: PPTX·DOCX 런 입력(`OfficeDocumentView.tsx` — 표 셀 런 포함), XLSX 수식줄·그리드 키 처리
  (`Preview.tsx`), 명령 패널 입력(`CommandPanel.tsx`), 모달 포커스 트랩(`use-focus-trap.ts`).
- 조합 종료 뒤 Enter/적용 1회 커밋 = Undo 1단계 흐름은 E2E로 확인했다.

## 검증 (실제 실행)

| 항목 | 결과 |
|---|---|
| `npm test` (Vitest) | PASS — 57 files · 686 tests (기존 660 + 신규 26) |
| `npm run typecheck` | PASS |
| `npm run build` (workbench) | PASS |
| `npx playwright test` (Chromium headless 1259) | PASS — 171 tests (기존 162 + 신규 9) |
| OS 실제 IME (macOS 두벌식, Windows MS IME) | NOT RUN (PO UAT) |
| Desktop G10 실기 / `releaseReady` | NOT RUN · 변동 없음(`releaseReady:false` 유지) |

신규 자동화 테스트
- `apps/workbench/src/lib/__tests__/r11-b-ime.test.ts` — 조합 판정·추적기·단축키 양보 12건
- `apps/workbench/src/lib/__tests__/r11-b-dirty.test.ts` — 실제 DOCX/PPTX 엔진으로 Q11 전이 7건
- `apps/workbench/src/lib/__tests__/r11-b-inspector.test.ts` — Q12 빈 상태·실제 대상 7건
- `tests/e2e/wo-r11-b-indep.spec.ts` — Q11·Q12·Q7(CDP `Input.imeSetComposition`) 9건
