# HANDOFF TO PICKLE A — WO-0002B (Gate B2)

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle B → Pickle A |
| 기준 `beta` | `6de8789` (WO-0002A Gate A2 포함) |
| B 작업 브랜치 | `feat/wo-0002-b` |
| 계약 | `0.3.0` 그대로 사용(변경 요청 없음) |
| A 소유 수정 | 없음 — diff 0줄 |

---

## 1. B가 A 표면에 추가로 기대하는 것 (요청)

| # | 요청 | 이유 | 우선순위 |
| --- | --- | --- | --- |
| 1 | `Transaction`(A306) 구현 | B209 Undo/Redo가 계약만 있고 비활성. UI는 준비됨(`btn-undo`/`btn-redo`·상태 칩) | 높음 |
| 2 | `resolveReference`의 DOCX 문단 수명주기(A307) | 문단 삽입/삭제 후 `pkref1:docx:paragraph`가 밀린다 — B는 선택을 `paragraphIndex`로 유지 | 중간 |
| 3 | 슬라이드 복제 시 차트/미디어 공유 해소(A302) 또는 공유 여부 API | B는 경고 문구만 표시 | 중간 |
| 4 | `pptx.table.insertColumn/deleteColumn`(현재 미지원) | 표 편집 UI가 행만 지원. 필요 시 B207 후속 | 낮음 |
| 5 | `docx.headerFooter` 신규 생성 | B는 기존 파트 편집만 노출(HANDOFF §3-9 준수) | 낮음 |

## 2. B가 확인한 A 산출물 검증

| 항목 | 결과 |
| --- | --- |
| `fixtures/pptx/base-deck.pptx` `c:axId` 정규화 | `qa:ooxml` **valid** (긍정 케이스로 추가) |
| `fixtures/pptx/complex-deck.pptx` | **valid** |
| `fixtures/docx/{base,complex}-report.docx` | **valid** |
| A의 28개 함수 실행 경로 | 워크벤치 `execute-function`·ObjectTools로 실제 호출(E2E 11~13) |
| `pkref1` 참조 | PPTX 슬라이드·도형 참조를 탐색기·검사기에 표시, `{ref}`로 편집 호출 |

## 3. B의 XLSX 표면 변경 (A가 알 것)

1. `packages/xlsx/src/browser/package.ts` — 패키지 증분 저장 API:
   `openWorkbookPackage` · `withBaseFingerprints` · `addSheetToPackage` · `duplicateSheetInPackage` ·
   `deleteSheetFromPackage` · `renameSheetInPackage` · `exportWorkbookPackage`.
2. `packages/xlsx/src/browser/range.ts` — 범위/서식/병합 순수 함수.
3. `packages/xlsx/src/browser/styles-patch.ts` — styles.xml 증분 패처.
4. `command.ts`의 `CommandContext.package?` — 있으면 `export-xlsx`가 패키지 경로를 쓴다.
5. `Sheet` 모델은 **그대로**다(계약 변경 없음). 병합 슬레이브는 리더와 같이 `{value:null}`.

## 4. 검증 상태 (A가 재사용할 증거)

| 항목 | 결과 |
| --- | --- |
| `npm run typecheck` | PASS |
| `npm test` | 341/341 PASS (A 298 + B 43) |
| `npm run build` | PASS |
| `npm run test:e2e` | 32/32 PASS (기존 18 + B2 14) |
| `npm run qa:ooxml` | 긍정 8 · 부정 1 PASS |
| 문서 | `docs/engineering-b/wo-0002/{ENGINEERING_REPORT,QA_REPORT,INTEGRATION_REPORT,this}.md` |

NOT RUN: 실제 Office 재열기, 렌더 프리뷰 대조, Node 24 로컬(CI에서 확인).

## 5. A 인수 체크리스트

- [ ] `git diff 6de8789 -- packages/{contracts,core,opc,pptx,docx} apps/cli adapters/mcp` = 0줄 확인
- [ ] B 소유 `apps/workbench`·`packages/xlsx`만 변경됐는지 확인
- [ ] `ObjectKind` 신규 값(`section`·`headerFooter`·`notes`) 처리 확인(B는 default 처리)
- [ ] `Transaction` 일정 회신
- [ ] `docs/release/` OSS 표에 새 의존성 없음 확인(B는 새 OSS를 쓰지 않았다 — fflate·fast-xml-parser 그대로)
