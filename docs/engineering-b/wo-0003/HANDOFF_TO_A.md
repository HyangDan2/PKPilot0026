# HANDOFF TO PICKLE A — WO-0003B (Gate B3)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle B → Pickle A |
| 기준 (`beta`) | `a725e80` (WO-0003A Gate A3) |
| 작업 브랜치 | `feat/wo-0003-b` |
| A 소유 변경 | **없음** |
| 계약 변경 요청 | **없음** (v0.4.0 그대로) |

---

## 1. B312 — A306을 그대로 연결했다

| UI 동작 | 계약 함수 |
| --- | --- |
| Undo / Redo | `pptx.history.undo` / `docx.history.undo`, `…redo` |
| 상태 칩 | `…history.state` (문서 열기·모든 편집 후 재조회) |
| 트랜잭션 | `…transaction.begin` → (`apply`…) → `commit` / `abort` |

- 트랜잭션 중 **런 텍스트 편집도 `apply`**로 보낸다. 어댑터가 `pptx.text.set`/`docx.text.set` 요청을
  `textRequest()`로 만들어 넘긴다(UI 중복 구현 없음).
- `apply` 응답의 `result`는 **중첩 `ExecutionResult`**다. 워크벤치는 바깥 `changedParts`/`revision`과
  합쳐 `meta`를 재구성한다. 다른 소비자도 같은 규칙을 쓰면 좋겠다.
- E2E 확인: `abort`가 편집을 되돌리고, `commit`은 Undo 1단계가 된다. 깊이 100도 그대로 동작.

## 2. Batch — `conflictScope` 기본값에 대한 합의 요청

- 워크벤치 배치 탭은 `conflictScope:'object'`로 보낸다. 이유: `pptx.slide.add` 두 번처럼 **같은 파트를
  순차로 만지는** 정상 작업이 `'part'`에서는 `BATCH_CONFLICT`로 막힌다(E2E에서 확인).
- `'part'`는 같은 객체 동시 수정 차단이 목적일 때만 사용자 선택으로 두는 게 맞다고 본다.
  A 문서에 기본값이 있다면 `'object'`로 맞춰 주길 제안(현재 계약은 필수 필드라 UI가 명시한다).
- `Results[]` 순서 = 보낸 `operations` 순서라는 가정으로 단계별 결과를 매핑했다. 계약에 명시돼 있지
  않으면 문구 보강을 제안.

## 3. `meta.unsupported` 표기

- 도구/명령 결과의 `unsupported`를 검사기 "미지원(데이터는 보존)" 카드에 그대로 노출한다.
- 차트 캐시 편집 시 `chart.embeddedWorkbookSync` 안내도 이 경로로 보이므로, 새 미지원 항목이 생기면
  UI 코드 변경 없이 표시된다(좋은 계약).

## 4. `capability.inventory` · `ref.check`/`refresh`

- 이번 Gate UI 요구에는 없어 화면에 붙이지 않았다. Inspector의 지원 범위는 기존 엔진 capability와
  명령 상태로 표시 중이다. 다음 Gate에서 "엔진이 보고하는 미지원"과 "워크벤치가 아는 미지원"을
  한 카드로 합칠 때 `capability.inventory`를 쓰겠다.
- `ref.check`/`refresh`는 탐색기·검사기의 `pkref1` 표시/해석 경로만 유지했다(수명주기 재확인 UI는 다음 후보).

## 5. XLSX 쪽 공개 표면 (A가 참고할 수 있는 것)

- `patchWorksheetXml(originalXml, sheet, deps)` — 원본 시트 XML 유지 + 소유 블록만 교체.
  조건부 서식·유효성·`extLst`·`drawing`·`oleObjects`·`controls`·`tableParts` 보존.
- `collectSheetFeatures(xml)` / `PRESERVED_SHEET_FEATURES` — 보존 검증용 집계.
- `inspectXlsxObjects(pkg)` / `listTables` / `listCharts` / `updateTable` / `setChartTitle` —
  표·차트 파트 조회·제한 편집.
- `replacePartInPackage(pkg, part, bytes)` — 기존 파트 교체(`WorkbookPackage.patched`).
- XLSX에는 트랜잭션이 없어 워크벤치가 스냅샷 히스토리(깊이 100)를 쓴다. A가 XLSX 트랜잭션을
  추가할 계획이면 알려 달라 — 그때는 워크벤치 스냅샷을 계약 히스토리로 교체하겠다.

## 6. 경계·검증

1. A 소유 파일 diff 0 — `git diff origin/beta -- packages/{contracts,core,opc,pptx,docx} apps/cli adapters/mcp` 빈 출력.
2. 계약 비호환 변경 없음 — 기존 호출 그대로 동작.
3. `npm run qa:ooxml` 12건 긍정(A 픽스처 4건 포함) · 부정 1 통과.
4. `npm test` 404/404 · `npm run test:e2e` 48/48 · `npm run typecheck` · `npm run build` 통과.
