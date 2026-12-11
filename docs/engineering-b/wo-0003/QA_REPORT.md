# QA REPORT — WO-0003B (Gate B3)

기준: `beta@a725e80` → 최종 `beta@a30401e` · 브랜치 `feat/wo-0003-b` · Node 20.19.5 · Chromium(Playwright)

## 1. 게이트 명령 결과

| 명령 | 결과 | 비고 |
| --- | --- | --- |
| `npm run typecheck` | **PASS** | packages · node 드라이버 · workbench |
| `npm test` | **PASS 404/404** (39 files) | 기존 395 + B301~B304 9 |
| `npm run build` | **PASS** | workbench Vite production |
| `npm run test:e2e` | **PASS 48/48** | 기존 32 + Gate B3 16 |
| `npm run qa:ooxml` | **PASS** 긍정 12 · 부정 1 | Open XML SDK `ooxml-validate 0.0.5` |

## 2. 스키마 오라클 (`npm run qa:ooxml`)

```
✓ 브라우저 엔진 산출물(픽스처)
✓ 브라우저 엔진 생성(데모)
✓ 세션 편집 후 내보내기
✓ 패키지 증분 저장(시트 추가)
✓ 고급 XLSX 픽스처 (조건부 서식·개체)          ← B304
✓ 고급 픽스처 편집 산출물 (보존 경로)          ← B302·B303
✓ 고급 픽스처 객체 편집 산출물 (표·차트)        ← B301
✓ 대형 워크북 (B306)
✓ PPTX 기본/복합 덱 · DOCX 기본/복합 문서 (A 픽스처)
✓ 부정 통제 — [Content_Types].xml 제거 → invalid
✓ 오라클 통과 (긍정 통제 12건 · 부정 통제 1건)
```

핵심: **조건부 서식·OLE·컨트롤이 들어 있는 시트를 다시 쓴 산출물**과 **차트 제목을 패치한 산출물**이
SDK 스키마를 통과했다. 오라클은 요소 순서·자식 요소·필수 속성을 실제로 본다
(초기 픽스처의 `x14:cfRule` 자식 오류를 이 오라클이 잡아 수정했다).

## 3. Vitest — `packages/xlsx/test/advanced-preservation.test.ts` (9건)

| WP | 검증 내용 |
| --- | --- |
| B302 | 시트 편집 후 `conditionalFormatting` 2블록·`dataValidations`·`extLst`·`autoFilter`·`hyperlinks`가 남고, 조건부 서식/유효성 블록이 **원본과 문자열 단위로 동일** |
| B302 | 행 높이(`ht="24" customHeight="1"`), 숨김 행(`hidden="1"`), 열 너비·열 서식 유지 |
| B302 | 새 병합 추가 시 `mergeCells`가 `conditionalFormatting` **앞**에 삽입(스키마 순서) |
| B303 | 개체 시트 편집 후 `drawing`·`oleObjects`·`controls` 유지, 시트 관계·drawing·chart·media·embedding·ctrlProps **바이트 동일**, 관계 대상 3건 확인 |
| B303 | 표 시트 편집 후 `tableParts`·`table1.xml` 바이트 동일 |
| B301 | 표/차트/개체 인벤토리(이름·범위·열·시리즈·개수) 해석 |
| B301 | 표 속성 편집 → 표 파트만 `patchedParts`, 시트 바이트 불변, 합계 행 해제 시 `autoFilter` 범위 확장 |
| B301 | 표 이름 규칙(공백·중복) 거부 |
| B301 | 차트 제목만 변경, 차트 종류·시리즈 참조·시트·drawing 바이트 불변 |

## 4. Playwright — `tests/e2e/workbench-b3.spec.ts` (16건)

| 영역 | 시나리오 |
| --- | --- |
| B301·B302·B303 | 고급 픽스처를 열면 Inspector에 `SalesTable`·`매출 차트`·`conditionalFormatting 2`·`oleObject 1`·`control 1` |
| B301·B302 | 차트 제목 변경 → 저장(검증 통과) → 재개방에서 새 제목·조건부 서식 유지 |
| B302·B303 | 시트 편집 → 저장 → 재개방에서 값·조건부 서식·유효성·OLE·컨트롤 유지 |
| B301 | 표 이름 변경 → 저장 → 재개방에서 새 이름 |
| B306 | 1,200행 시트가 `data-virtualized="true"`, 렌더 행 < 120, 끝행(`data-row=1201`)까지 스크롤, 밀도 토글 |
| B312 | XLSX 셀 편집 → Undo로 사라짐 → Redo로 복원 |
| B311 | XLSX 배치 2단계(쓰기+서식) → 단계별 결과, 커밋 · 값 확인 |
| B311 | XLSX all-or-nothing: 1단계 성공 후 2단계 실패 → `data-committed=false`, 1단계 값 취소 |
| B305 | PPTX 슬라이드 프리뷰 도형 배치·클릭 선택 → Inspector 연동, 슬라이드 전환 |
| B305 | 런 편집이 프리뷰에 즉시 반영 |
| B307 | DOCX 문단·표 조판 + 미지원(그림) 명시 |
| B312 | PPTX 트랜잭션: 취소 시 편집 소멸, 커밋 후 Undo 1단계로 원복 |
| B311 | PPTX `batch.execute` 두 슬라이드 추가(커밋) / 실패 배치 원자 롤백 |
| B313 | Inspector 검증 카드·미지원 표기·스냅샷 되돌리기 |
| B313 | 탐색기 리사이즈 핸들 드래그 → 폭 변경, 더블클릭 → 232px 초기화 |

기존 E2E 2건은 의도된 동작 변경으로 갱신했다:

- `workbench.spec.ts` — 좁은 화면: 패널 숨김 → **드로어 오버레이**(배경 클릭 닫기) 확인.
- `workbench-b2.spec.ts` — B208 "Undo/Redo 대기" → **엔진 히스토리 연결**(B209 해제) 확인: 편집 후 되돌리기 1 → 슬라이드 사라짐 → 다시 실행 → 복원.

## 5. 회귀

- 기존 PPTX/DOCX 28함수·E2E, XLSX 패키지 보존·서식·수식 테스트 모두 그대로 통과.
- `packages/{contracts,core,opc,pptx,docx}` diff 0 — A 소유 침범 없음.
- 오프라인 불변식(`tests/core/offline.test.ts`) 통과 — 프리뷰·객체 탐색도 네트워크 호출 없음.

## 6. 하지 못한 검증 (정직 기록)

| 항목 | 사유 | 대체 |
| --- | --- | --- |
| 실제 Excel에서 조건부 서식 렌더·OLE 더블클릭 동작 | 이 환경에 Excel/LibreOffice 없음 | Open XML SDK 스키마 + 재개방 모델 비교 + 파트 바이트 비교 |
| PowerPoint/Word 실기기 렌더 | 동일 | 엔진 재개방 E2E·SDK |
| Tauri WebView | 데스크톱 빌드 환경 아님 | 정적 워크벤치 E2E |
| 모바일 실기기 터치 드로어 | 헤드리스 Chromium 430px 뷰포트로 대체 | Playwright 드로어 테스트 |

## 7. Gate B3 판정

| WP | 상태 | 근거 |
| --- | --- | --- |
| B301 | PASS | 인벤토리 + 표/차트 제목 편집 + Vitest·E2E·SDK |
| B302 | PASS | 보존 블록 바이트 비교 + SDK |
| B303 | PASS | 관계 대상 파트 존재·바이트 비교 + SDK |
| B304 | PASS | 고급/대형 픽스처 생성·매니페스트 |
| B305 | PASS | 슬라이드 프리뷰 E2E |
| B306 | PASS | 가상화·밀도 E2E |
| B307 | PASS | 문서 프리뷰 E2E |
| B308 | PASS | 객체 인벤토리·검증 카드 E2E |
| B309 | PASS | 동적 기본값·형식 검증(명령 패널) |
| B310 | PASS | 이력 상세(시각·경고·오류·JSON) |
| B311 | PASS | XLSX·PPTX 배치 커밋/롤백 E2E |
| B312 | PASS | 엔진 히스토리·트랜잭션 E2E + XLSX 스냅샷 E2E |
| B313 | PASS | 검증·미지원 표기 E2E |

## 8. 배포·최종 기록

| 항목 | 값 |
| --- | --- |
| 코드 PR | **#22** `feat/wo-0003b` → `beta` 스쿼시 머지 `2345a4a` (WO-0004A `87e6664` 위) |
| 후속 수정 | **#23** 검사기 지원 범위 문구 `5b0d2da` · **#24** 엔진 카드·검증 판정 `f53a544` · **#27** 헤더/상태바 기준선 `a30401e` |
| 최종 `beta` | **`a30401e`** |
| CI (beta push) | typecheck · test · build Node **20/24** PASS · Playwright smoke PASS · OOXML Schema Oracle PASS |
| GitHub Pages | Deploy Workbench **success** |
| 라이브 | `https://hyangdan2.github.io/PKPilot0026/` **HTTP 200** |
| 스크린샷 | `downloads/pkpilot0026_wo0003b_workbench.png` (고급 픽스처를 연 라이브 화면 — 객체 인벤토리·보존 표기·Gate B3 카드) |
| 머지 후 테스트 | `npm test` **439/439**(A5 포함) · E2E **48/48** · 오라클 긍정 12·부정 1 |
