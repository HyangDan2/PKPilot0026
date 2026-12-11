# INTEGRATION REPORT — WO-0002B ← WO-0002A (Gate A2)

| 항목 | 값 |
| --- | --- |
| B 브랜치 | `feat/wo-0002-b` |
| 기준 `beta` | `6de8789` (`b9d3872` WO-0002A 스쿼시 머지 + 문서 커밋) |
| 머지 결과 | PR #13 스쿼시 머지 → `beta` **`e8bd8c1`** |
| 계약 | `@pkpilot0026/contracts` **0.3.0** |
| A 소유 파일 변경 | **0줄** — `git diff 6de8789 -- packages/{contracts,core,opc,pptx,docx} apps/cli adapters/mcp docs/engineering-a fixtures` 결과 없음 |
| 병합 방식 | `git merge FETCH_HEAD` — 충돌 0건(B는 `packages/xlsx`·`apps/workbench`·`scripts`·`tests/e2e`만 수정) |

---

## 1. A가 준 표면을 B가 어떻게 썼는가

| A 산출물 | B 사용처 | 상태 |
| --- | --- | --- |
| `CONTRACT_VERSION 0.3.0` | `session.ts`가 `CONTRACT_VERSION` 참조(하드코딩 없음) | 변경 불필요 |
| `ObjectKind`: `section`·`headerFooter`·`notes` | 탐색기·검사기에서 `kind` 문자열 switch에 default 처리, `headerFooter` 노드 추가 | 반영 |
| `ObjectSummary.ref` | 탐색기 PPTX 슬라이드·도형 `pkref` 배지, 검사기 `참조(pkref1)` 행 | 반영 |
| `ObjectSummary.attributes` | 무시(현재 UI에 표시할 속성 없음) | 무시 |
| `DocumentValidation.warnings` | 무시 | 무시 |
| `reference.ts` (`objectRef`·`parseObjectRef`·`resolveReference`) | PPTX 어댑터 `resolveReference`, `refForTarget`, ObjectTools `{ref}` 대상 지정 | 반영 |
| PPTX 15 함수 | `OfficeDocument.execute()` + ObjectTools + `execute-function` 명령 | 배선 완료 |
| DOCX 13 함수 | 동일 | 배선 완료 |
| `PPTX_CAPABILITY`/`DOCX_CAPABILITY` 갱신 | 검사기 Capability 카드(수동 목록, A 표와 일치) | 반영 |
| `fixtures/pptx/base-deck.pptx` 정규화 | `qa:ooxml` 긍정 케이스 추가 → valid 확인 | 검증 |
| `Transaction` 계약(정의만) | 툴바 Undo/Redo 비활성·상태 표시(B209 준비) | 대기 |

### 1.1 어댑터 표면 추가 (`apps/workbench/src/lib/office.ts`)

```ts
execute(functionId: string, request: unknown): Promise<ExecutionResult<unknown>>
resolveReference(ref: string): ResolvedObjectReference
objects(): readonly ObjectSummary[]      // inventory.objects (ref 포함)
refresh(): void                          // 편집 후 inventory 재읽기
```

## 2. 화면 배선 매핑

| 선택 객체 | 도구(ObjectTools) | functionId |
| --- | --- | --- |
| PPTX 슬라이드 | 추가·복제·삭제·이동·노트 쓰기/읽기 | `pptx.slide.{add,duplicate,delete,move}`, `pptx.notes.{setText,inspect}` |
| PPTX 도형 | 위치·크기(인치→EMU)·텍스트·삭제 | `pptx.shape.{setGeometry,setText,delete}` |
| PPTX 표 | 셀 텍스트·행 삽입/삭제 | `pptx.table.{setCellText,insertRow,deleteRow}` |
| PPTX 그림 | 대체 텍스트·교체(같은 포맷) | `pptx.image.{setAltText,replace}` |
| DOCX 구역 | 문단 목록·삽입·섹션 읽기/페이지 설정·머리글 읽기·그림 목록 | `docx.paragraph.list`, `docx.paragraph.insert`, `docx.section.{inspect,setPage}`, `docx.headerFooter.inspect`, `docx.image.inspect` |
| DOCX 문단 | 텍스트 교체·뒤에 삽입·삭제 | `docx.paragraph.{setText,insert,delete}` |
| DOCX 그림 | 교체 | `docx.image.replace` |
| 공통 | functionId + JSON 직접 실행 | `execute-function` (전체 28함수) |

## 3. 두 엔진의 보존 모델 비교

| 항목 | XLSX (B) | PPTX/DOCX (A) |
| --- | --- | --- |
| 단위 | ZIP 엔트리(파트) | OPC 파트 + `PackagePartStore` |
| 저장 | 내용이 바뀐 시트 파트만 재작성, 나머지 바이트 보존 | 바뀐 파트만 재작성, 나머지 바이트 보존 |
| 서식 | `styles.xml`에 xf 추가(기존 인덱스 보존) | 파트 내 XML 외과적 수정(서식 정의 보존) |
| 변경 없음 | 모든 지문 동일 → 원본과 동일 파트 집합(재압축) | 입력 바이트 그대로 반환 |
| 검증 | 재개방 모델 diff + 보존 파트 바이트 재확인 | `ExecutionResult.meta.changedParts` + 재개방 비교 |

차이: XLSX는 ZIP 재압축 때문에 "변경 없음 = 바이트 동일"이 아니다(파트 내용은 동일).
PPTX/DOCX는 변경이 없으면 입력 바이트를 그대로 돌려준다. 이 차이는 HANDOFF_TO_A 4절에 적었다.

## 4. 충돌·회귀

- 병합 충돌: 없음.
- `npm test`: A의 298 + B의 43 = **341/341**.
- 기존 E2E 18건: DOM 재구성(`office-view` → `pane-preview`)만 셀렉터 갱신, 의미 동일, 전부 통과.
- `qa:ooxml`: A 픽스처 4종 + B 산출물 4종 = 긍정 8 · 부정 1 통과.

## 5. A에 요청/확인할 것

1. `Transaction` 구현(A306) 일정 — B209는 UI 준비만 되어 있고, 구현이 오면 어댑터에 연결한다.
2. DOCX 문단 참조(`pkref1:docx:paragraph?...`)는 인덱스 기반이라 문단 삽입/삭제 후 밀린다
   (HANDOFF §2.4·A307). B는 선택 상태를 `paragraphIndex`로 들고 있어 같은 한계를 그대로 가진다.
3. 슬라이드 복제 시 차트/미디어 공유(A302 전) — B는 경고 문구로 표시만 한다.
4. `qa:ooxml`에 A 픽스처 4종을 긍정 케이스로 추가했다(요청 §4-9). A가 픽스처를 바꾸면 CI가 잡는다.
5. `ObjectKind`의 `section`은 DOCX 검사기 카드에 아직 별도 노드로 노출하지 않았다
   (섹션은 `docx.section.inspect` 도구 결과로 확인). 필요하면 B205 후속에서 노드로 승격한다.
