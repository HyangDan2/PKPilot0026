# INTEGRATION REPORT — WO-0003B ↔ WO-0003A

| 항목 | 값 |
| --- | --- |
| 기준 `beta` | `a725e80` — WO-0003A 코드 `676ce1d` + 하드닝 `2c5930a` + 문서 PR #20 |
| 최종 `beta` | `a30401e` (B 코드 PR #22 `2345a4a` + 후속 #23·#24·#27, WO-0004A `87e6664`·WO-0005A `100bc9a` 위) |
| 계약 | `@pkpilot0026/contracts` **v0.4.0** |
| A 소유 diff | **0** (`packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/mcp`) |
| 계약 변경 요청 | 없음 |

## 1. A306 Transaction·History 연결 (B312 / B209 해제)

워크벤치는 엔진 계약을 **있는 그대로** 호출한다(우회·재구현 없음).

| UI | 호출 | 사용 필드 |
| --- | --- | --- |
| 툴바 Undo/Redo | `pptx.history.undo` / `docx.history.undo`, `…redo` | `UndoRedoResult.revisionBefore/After`, `history` |
| 되돌리기 상태 칩 | `…history.state` | `HistoryState.{canUndo,canRedo,undoDepth,redoDepth,revision}` |
| 트랜잭션 시작 | `…transaction.begin` | `TransactionStatus.transactionId` |
| 트랜잭션 중 편집 | `…transaction.apply` | 응답 `{result, changedParts, revision}` → 중첩 `ExecutionResult`를 화면 계약으로 정규화 |
| 커밋/취소 | `…transaction.commit` / `…abort` | `operations`, `changedParts`, `undoPointCreated` |

- 트랜잭션 중 **런 텍스트 편집**(`pptx.text.set`/`docx.text.set`)도 `apply`를 거치도록 어댑터에
  `textRequest()`를 추가했다(요청 모양을 UI가 중복 구현하지 않게).
- 엔진 `history.state`는 문서를 열 때·모든 편집 후에 다시 읽어 UI를 실제 상태와 맞춘다.
- 실측 E2E: PPTX에서 `begin → edit → abort` 시 편집이 사라지고, `begin → edit → commit` 후
  `undoDepth=1`이며 한 번의 Undo로 커밋 전 상태로 돌아간다.

### XLSX에 대한 판단

A306은 PPTX·DOCX 엔진에만 있다. XLSX는 모델이 불변 객체이고 `XlsxDocument`에 트랜잭션이 없으므로,
워크벤치가 `Workbook + WorkbookPackage + dirty` **스냅샷 스택**(깊이 100)을 `HistoryState` 모양으로
구현했다. 새 편집은 redo를 비우고, Undo/Redo 칩은 "스냅샷"으로 출처를 표시한다.
A에 XLSX 트랜잭션 추가를 요청하지 않는다(요구 범위 밖, 계약 비호환 위험 회피). 필요해지면 별도 WO로 제안.

## 2. CommandResult · Batch · Capability

| 항목 | 통합 방식 |
| --- | --- |
| `CommandResult`(contracts/command) | 워크벤치 이력은 계속 `@pkpilot0026/xlsx`의 동일 필드 타입을 쓰지만, 필드가 계약과 같아 교체 비용 없음. 이번 WO에서는 A 파일 import를 늘리지 않았다(B 소유 최소 변경). |
| `*.batch.execute` | PPTX·DOCX 배치 탭이 **엔진 배치**에 직접 위임. `conflictScope:'object'`(같은 객체 충돌만 차단) — 두 개의 `slide.add`가 같은 파트를 만져도 정상 커밋됨을 E2E로 확인. `committed`·`results[]`·`skipped`를 단계별 OK/ERR/SKIP로 표시. |
| `capability.inventory` | Inspector의 "이 형식에서 실제로 되는 것"은 기존 엔진 capability/명령 상태를 사용. A의 inventory 호출은 추가하지 않았다(중복 정보). |
| `ref.check`/`ref.refresh` | 이번 Gate UI 요구에 없어 화면에 붙이지 않았다. 탐색기의 `pkref1` 표시·해석(`resolveReference`)은 기존 경로 유지. |
| `meta.unsupported` | 도구/명령 결과의 `unsupported`를 검사기·미지원 카드에 그대로 노출(B313). |

## 3. 보존 경계 확인

- `npm run qa:ooxml`이 A 픽스처(PPTX 2·DOCX 2)를 포함해 12건 긍정 통과 — 우리 변경이 A 산출물 형식에
  영향을 주지 않았다.
- `git diff --stat origin/beta -- packages/contracts packages/core packages/opc packages/pptx packages/docx apps/cli adapters/mcp` → **빈 출력**.
- 루트 설정·lockfile·워크플로 변경 없음(신규 런타임 의존성 0). `npm ci` 그대로 동작.

## 4. 서로 알아야 할 것

1. DOCX·PPTX 프리뷰는 엔진이 주는 `shapes()`/`runs()`만으로 그린다. 그림 바이트·차트 렌더 API가
   생기면 프리뷰가 바로 확장된다(현재는 명시적 미지원 표기).
2. 트랜잭션 apply 응답의 `result`는 중첩 `ExecutionResult`다. UI가 `meta.changedParts`를 쓰려면
   바깥 `changedParts`와 합쳐야 한다(워크벤치가 그렇게 정규화했다).
3. XLSX 시트 재작성은 이제 **원본 XML 패치**다. A가 XLSX XML 유틸을 재사용할 일이 있으면
   `patchWorksheetXml`·`collectSheetFeatures`를 참고할 수 있다(공개 export).
