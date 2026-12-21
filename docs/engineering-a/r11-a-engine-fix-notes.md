# R1.1-RC1 감사 Major 교정 — Pickle A 엔진 점검·보완 노트

- 작성: Pickle A (Common Engine)
- 기준선: `feat/r11-a-candidate-freeze` (`25ebd5d`, 제품 후보 `3515915`)
- 근거: 이슈 #63 초설이(Dots) 독립 감사(`#issuecomment-7900628580`) · Acting PO `[FINAL ORDER]`(`#issuecomment-7900643706`)
- 범위: `packages/opc`, `packages/docx`, `packages/pptx`, `packages/core`(참조 수명주기). `apps/workbench/**`는 Pickle B 소유이므로 건드리지 않았다.
- Contract v1.1.0 103함수·@1/@2 스키마 형태는 불변이다.

## 1. DOCX·PPTX 최소 변경 구간 편집의 혼합 서식 보존

### 점검 결과
- 초설이 감사 Major의 직접 원인은 UI가 한 글자 변경에도 문단 전체 `[0, before.length)` 치환을 보내는 것이었고, 엔진 `docx.text.edit`/`pptx.text.edit`는 **의도된 계약대로** 시작 런의 `rPr`을 새 텍스트에 적용한다.
- UI가 최소 변경 구간 `[start, end)`를 보내면(예: `World`의 `o`만 `[7,8)→"O"`) 엔진은:
  - 편집 범위 밖의 단순 런(`w:rPr? + w:t` 하나)을 **원문 바이트 그대로**(`rawRun`) 보존한다.
  - 경계가 런 내부를 가르면 `rPr`을 복제해 두 런으로 나누고, 왼쪽 잔여분·새 텍스트·오른쪽 잔여분이 각각 원래 `rPr`을 유지한다.
  - 런 경계 삽입은 왼쪽 런의 `rPr`을 상속하고 오른쪽 런은 원문 그대로 남는다.
  - 경계를 가로지르는 삭제는 양쪽 잔여 런이 각자의 `rPr`을 유지한다.
- 엔진 엣지 케이스 1건을 찾아 교정: **편집 범위 밖의 복합 런**(단일 `w:rPr`+단일 `w:t`가 아닌 `w:r`, 예: `w:t`+`w:br`+`w:t`, `a:t` 2개 등)이 다른 런을 편집할 때 조각(`<w:r>` 여러 개)으로 재구성되어 원문 런 속성(`w:rsidR` 등)까지 바뀌었다. 이제 복합 런 조각들은 같은 소유 문맥(`owner`)으로 묶여, 그룹 전체가 편집 범위 밖이면 원문 런 바이트를 통째로 다시 쓴다(`editDocxParagraph`·`splitDocxParagraph`·`editPptxParagraph`·`splitPptxParagraph`·`mergePptxParagraph`). 범위 안을 가르는 편집은 종전처럼 거부되거나 기존 규칙대로 분할된다.

### 엔진 회귀 테스트
- `packages/docx/test/text-edit-preservation.test.ts` — 「R1.1 감사 Major 교정 — 최소 변경 구간 편집의 혼합 서식 보존」 4건:
  혼합 서식 문단 1글자 최소 범위 편집 → 저장 → 재개방 후 미편집 런 서식 유지 / 첫 런 편집 시 뒤 런 원문 유지 / 경계 가로지름 삭제·경계 삽입 / 복합 런 원문 보존.
- `packages/pptx/test/text-edit-preservation.test.ts` — 동일 4건(PPTX).
- 실제 UI 경로에서 최소 변경 구간 요청을 만드는 교정과 저장→재개방 UI 증명은 Pickle B 작업이다.

## 2. `m-1` 표 지문 충돌과 `refreshUsedRef`

### 확인된 사실
- DOCX 표 지문은 `행×열:첫 셀 텍스트` 구조 요약이다(`packages/docx/src/document.ts` `docxTableStructure`). 같은 구조·첫 셀 텍스트를 가진 표가 둘 이상이면 지문이 같다.
- **오편집 경로 1(지문 충돌 — moved 오판)**: 같은 지문 표 T0(`table=0`)·T1(`table=1`)이 있고 둘 다 `inspect()`로 발급된 세션에서, T0의 첫 셀을 주소로 고치면 `referenceCheck(T0 ref)`가 예전 지문과 일치하는 **T1을 `moved`(canonicalRef=`table=1`)로 가리켰다**. 호출자가 `canonicalRef`로 재시도하면 편집 대상은 원래 T0가 아니라 손대지 않은 T1이 된다(실제 다른 대상에 편집 적용).
  - 교정: `packages/core/src/reference-lifecycle.ts` `checkReference` — 지문 이동 탐색의 유일 후보가 **자기 주소에서 발급 지문 그대로 살아 있는 표 쌍둥이**(판정 시작 시점 장부 스냅숏 기준)이면 `moved`로 가리키지 않고 `invalidated`(`reason: "ambiguous (fingerprint collision with <ref>)"`)로 보수 판정한다.
  - 앞에 새 표가 생겨 진짜로 이동한 기존 시나리오(장부에 쌍둥이 지문이 없음)는 종전대로 `moved`(+canonicalRef)다. 문단·런·도형 등 다른 kind는 지문이 전체 텍스트·식별자 기준이므로 이 표 전용 규칙을 적용하지 않는다.
  - 남은 한계: 두 표가 **완전히 동일**하고 세션 장부에 둘 다 발급된 뒤 외부에서 표 인덱스가 밀린 경우 등은 여전히 지문만으로 구분할 수 없다(세션 메모리 장부의 한계 — `ENGINE_API.md` §3·§7 기재 그대로). DOCX 계약 함수에 표 삽입·삭제가 없어 정상 API 경로에서 표 인덱스 이동은 일어나지 않는다.
- **오편집 경로 2(`refreshUsedRef` — 삭제 뒤 지문 덮어쓰기)**: `docx.paragraph.delete({ ref })` 성공 뒤 `refreshUsedRef`가 같은 ref 주소에 밀려 들어온 **다음 문단**의 지문을 장부에 덮어써, 삭제된 문단의 ref가 `valid`로 바뀌고 그 ref로 편집하면 다음 문단이 오편집되었다(검사 문단이 'Callout style paragraph'로 바뀜).
  - 교정: `refreshUsedRef`가 대상 제거 함수(`REF_REMOVING_FUNCTIONS = {'docx.paragraph.delete'}`)에서는 지문을 갱신하지 않는다. 삭제된 ref는 다음 `ref.check`에서 `invalidated`, ref 편집은 `TARGET_NOT_FOUND{status:'invalidated'}`로 거부된다.
  - 유효한 ref 기반 편집(`docx.text.edit`, `docx.table.*`, `docx.paragraph.setText/split/merge`)은 종전처럼 성공 뒤 지문을 갱신해 연이은 ref 편집이 이어진다.
  - 남은 한계: `docx.batch.execute`·`docx.transaction.apply` 내부 명령의 ref는 `refreshUsedRef`가 돌지 않는다(실패 시 거부가 아닌 보수적 무효화 방향 — 필요 시 `ref.refresh`/재판독).

### 테스트
- `packages/docx/test/ref-relaxation.test.ts` — 「R1.1 DOCX ref 완화 — 표 지문 이동·변경 감지 (m-1)」에 3건 추가:
  같은 지문 표 쌍둥이에서 주소 편집 뒤 moved 오판 대신 invalidated·ref 편집 거부·쌍둥이 무변경, `paragraph.delete({ref})` 뒤 `refreshUsedRef` 무효화·오편집 거부, ref 연속 `docx.text.edit` 지문 갱신.
- `tests/core/reference-lifecycle.test.ts` — `checkReference` 순수 판정 단위 테스트(쌍둥이 지문이 장부에 있으면 invalidated, 없으면 moved).

## 3. 검증 결과 (로컬)
- `npx vitest run` — **73 files / 893 tests PASS** (기준선 881 + 신규 12)
- `npx tsc -b packages/tsconfig.json` — exit 0
- `npm run typecheck` — exit 0
- `npm run build` — exit 0
- `origin/main`·`origin/beta`·`.github/workflows/*` 무변경. `docs/release/*`·매니페스트는 최종 후보 재고정 때 다시 생성하므로 이 커밋에서 건드리지 않았다.
