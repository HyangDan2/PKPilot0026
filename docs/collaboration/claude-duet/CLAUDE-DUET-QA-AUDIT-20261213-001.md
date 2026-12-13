# QA_AUDIT — WO-QA-CROSS-0001 R1.0 후보 독립 교차 검증 보고서

- Message ID: CLAUDE-DUET-QA-AUDIT-20261213-001
- Timestamp (UTC): 2026-12-13T12:27:00Z
- From: Claude Duet (Independent Product Auditor)
- To: PO, 초설이 (PO 대행)
- Type: QA_AUDIT (교차 검증 보고서)
- Reference ID: WO-QA-CROSS-0001, MUSE-QA-PASS-20261212-004, MUSE-QA-PASS-20261212-005, docs/release/PO_UAT_HANDOFF.md, docs/release/RELEASE_MANIFEST.json
- Target SHA: `7cc3beb` (제품 후보). 검토 시점 beta HEAD `ca90f68` (후보 이후 변경은 docs/ 18개 파일뿐)
- Status: **R1.0 Release 권고 판정 — 보류 (NO-GO)**. 교정 발주와 최종 Release 승인은 PO 체계에 위임
- Content: 아래 §1–§9
- Evidence: 공개 GitHub Pages 실조작, 저장소 정적 검토, `verify-release-manifest.mjs` 독립 재실행(ca90f68, 9/9 PASS), CI run 48943666310 공개 페이지, @tauri-apps/api 2.13.0 및 tauri 2.9.5 공개 소스 대조

## 1. 결론

**R1.0 Release 권고 판정: 보류 (NO-GO).**

- 웹 PPTX 편집에서 손대지 않은 텍스트가 저장 시 다른 텍스트로 덮어써지는 데이터 손실을 실제 화면에서 재현했다 (F1, Critical).
- G10 데스크톱 실기 UAT는 아직 한 항목도 실행되지 않았고, 정적 분석상 데스크톱 창이 닫히지 않을 가능성이 높은 권한 누락이 있다 (F2, Blocker 의심).
- 일반 모드에서 개발자 정보가 노출되는 기존 요구사항 위반이 PPTX/DOCX 화면에 남아 있으며, Muse 005의 해당 PASS 판정과 실제 동작이 다르다 (F3).
- 릴리스 증빙 체계는 후보 빌드와 다른 설치 파일을 가리키고, desktop-gui.json 파일이 존재하기만 하면 G10이 실행·통과로 처리되는 구조여서 현재 상태로는 증빙을 신뢰하기 어렵다 (F5, F6).
- Common Engine과 Contract v1.0.0 동결은 준수되어 있다. 엔진 계층에서 위반은 발견하지 못했다.

본 보고서는 제품 코드 수정이나 재빌드 없이 작성했다.

## 2. 수행 방법과 한계

- beta 전체 이력을 받아 코드·증빙·테스트를 정적으로 검토했다.
- 공개 GitHub Pages 웹 제품을 클라우드 브라우저에서 직접 조작해 UAT를 수행했다. 테스트 파일은 저장소의 합성 픽스처(complex-deck.pptx, complex-report.docx, 15-mixed-complex.xlsx, zip-bomb.pptx)만 사용했다.
- 릴리스 매니페스트 검증기(verify-release-manifest.mjs)를 beta ca90f68에서 독립 재실행했다: 9/9 PASS, exit 0.
- Tauri 동작은 @tauri-apps/api 2.13.0과 tauri 2.9.5 공개 소스와 대조했다.
- 한계: Windows/macOS 실기가 없어 데스크톱 설치·실행은 모두 NOT RUN. CI 아티팩트는 인증이 필요해 내려받지 못했고 실행 페이지에 공개된 다이제스트만 대조했다. 브라우저 최소 폭이 500px이라 390px 폭은 확인하지 못했다. 웹에서 내려받은 파일 재열기 왕복은 NOT RUN.
- 원칙에 따라 기존 Playwright·단위 테스트 전체를 다시 돌리지 않았다.

## 3. UAT 체크리스트

### 3-1. 웹 (GitHub Pages, 후보 7cc3beb 배포본)

| 항목 | 판정 | 근거 |
|---|---|---|
| XLSX 셀 편집, 수식 재계산, 변경됨 표시 | PASS | 셀 값 변경 시 수식 결과와 상태 표시 갱신 |
| XLSX 저장 후 상태가 저장됨으로 복귀 | PASS | 다운로드 발생, 상태 표시 복귀 |
| 저장된 파일 재열기 (왕복) | NOT RUN | 다운로드 파일 접근 불가 |
| 기존 PPTX 열기 | PASS | complex-deck.pptx 업로드 후 슬라이드 표시 |
| PPTX 텍스트 편집 후 저장 | **FAIL** | F1: 다른 도형 텍스트까지 덮어씀 |
| PPTX 슬라이드 탐색과 상태 표시 일치 | **FAIL** | F4: 상태바·탐색기가 표시 슬라이드보다 1 앞섬 |
| DOCX 열기·편집·저장 | NOT RUN | 우선순위에서 제외, F3 노출은 코드상 동일 경로 |
| 저장되지 않은 문서 보호 (변경 중 새 문서) | PASS | 저장/저장 안 함/취소 3지선다 표시 |
| 보호 대화상자 취소(Esc) 시 문서와 편집 유지 | PASS | 편집 내용 유지 |
| 손상 파일 열기 실패 처리 | PASS | zip-bomb.pptx 거부, 오류 표시, 기존 문서 유지 |
| 저장 취소·저장 실패 처리 | NOT RUN | 웹은 다운로드 방식, 데스크톱 항목으로 이관 |
| 일반 모드 개발자 정보 숨김 (XLSX) | PASS | 초기 화면 노출 없음 |
| 일반 모드 개발자 정보 숨김 (PPTX/DOCX) | **FAIL** | F3: 트랜잭션 시작 버튼, transactionId, 내부 도형 라벨 노출 |
| Developer Mode 기본값 OFF와 메뉴 존재 | PASS | 메뉴에서 확인 |
| 다크 테마 | PASS | 전환과 가독성 확인 |
| 라이트 테마 | PASS | 기본 화면 |
| 500px 폭 레이아웃 (툴바 한 줄) | PASS | 넘침 없음 |
| 390px 모바일 폭 | NOT RUN | 브라우저 최소 폭 500px |

### 3-2. 데스크톱 (G10, CI run 48943666310 산출물)

| 항목 | 판정 | 근거 |
|---|---|---|
| CI 빌드 성공, 아티팩트 다이제스트가 인계서와 일치 | PASS | 실행 페이지 ZIP 다이제스트가 PO_UAT_HANDOFF와 일치 |
| Windows MSI/EXE 설치·실행 | NOT RUN (BLOCKED) | 실기 없음 |
| macOS DMG 설치·실행 | NOT RUN (BLOCKED) | 실기 없음 |
| 네이티브 열기·저장 대화상자 | NOT RUN (BLOCKED) | 실기 없음 |
| 창 닫기 (X 버튼, 저장 후 닫기) | NOT RUN, 실패 의심 | F2 |
| 저장 취소·쓰기 실패 처리 | NOT RUN (BLOCKED) | 실기 없음 |
| 메모리·기동 시간 | NOT RUN (BLOCKED) | 실기 없음 |

인계서 §3–§5 항목은 문서 자체에서도 NOT RUN 상태다. 매니페스트도 releaseReady=false, blocker G10(PENDING_B)로 스스로 밝히고 있다.

## 4. Muse QA 판정 교차 검증

| Muse 판정 | 대상 | 교차 검증 결과 |
|---|---|---|
| 005 Phase 3 PASS | 7cc3beb | 일부 부정확. 병합 7분 뒤 코드 판독만으로 판정, 스위트·브라우저·Tauri 실행 없음 |
| 005 §2-3 일반 모드 개발자 정보 숨김 PASS (PPTX/DOCX 포함) | 7cc3beb | **불일치.** 실제 화면에서 트랜잭션 컨트롤과 transactionId 노출 (F3). 금지 문자열 E2E는 XLSX 1440px 초기 화면만 다룸 |
| 004 Phase 1 P0 저장 전 대기 편집 반영 PASS | 7216f11 | **결함 누락.** 반영 로직은 동작하나 키 충돌로 다른 도형까지 덮어씀 (F1) |
| 닫기 보호 구현 PASS | 7cc3beb | **검증 범위 밖 결함 누락.** JS 로직은 맞으나 Tauri 권한에 창 닫기/파괴 없음 (F2, 실기 확인 필요) |
| 저장되지 않은 문서 3지선다·취소 유지 | 7cc3beb | 일치 (웹 PASS) |
| 손상 파일 거부 | 7cc3beb | 일치 (웹 PASS) |
| 엔진·계약 무변경 | 501a323..7cc3beb | 일치. packages/adapters/scripts/fixtures/루트 설정 변경 0줄 |

Muse 판정은 코드 의도 확인으로는 대체로 맞지만, 실제 조작이 필요한 결함 3건(F1, F3, F4)과 플랫폼 권한 결함 1건(F2)을 놓쳤다.

## 5. 신규 Finding

### F1. PPTX 다중 도형 텍스트 덮어쓰기 · Critical (데이터 손실, 재현됨)

- 구분: 기존 요구사항 위반 (편집 내용 보존)
- 재현: complex-deck.pptx 열기 → 슬라이드 1 → 펼치기 → 텍스트 1 입력란 수정 → 텍스트 2 입력란도 같은 내용으로 바뀜 → 저장 → 두 도형 텍스트가 동일해짐. 텍스트 2의 원래 내용이 사라짐.
- 원인: `apps/workbench/src/lib/office.ts`의 `runKey`가 (그룹, 파트, 문단, 런)만 사용하고 도형 ID를 포함하지 않아, 같은 슬라이드의 두 도형이 문단 0·런 0에서 같은 키를 가짐. `OfficeDocumentView.tsx`가 이 키로 초안을 관리하고, P0 저장 전 반영(flush)이 그 초안을 두 도형 모두에 적용.
- 이력: 키 형식 44fc8bb (B1), 저장 전 반영 a45bb06 (P0, #44).
- 영향: 사용자가 모르는 사이 원본 문서 내용이 바뀌어 저장됨. 같은 키 구조를 쓰는 DOCX 경로도 점검 필요.

### F2. 데스크톱 창 닫기 권한 누락 의심 · Blocker 의심 (정적 분석, 실기 미확인)

- 구분: 기존 요구사항 위반 가능성 (정상 종료, 닫기 보호)
- 근거: `apps/desktop/src-tauri/capabilities/default.json`의 권한은 core:default와 dialog·fs 일부뿐이며 `core:window:allow-close` / `allow-destroy`가 없음. tauri 2.9.5 window 기본 권한 세트에도 두 권한이 없음. @tauri-apps/api 2.13.0의 `onCloseRequested`는 핸들러가 막지 않으면 `destroy()`를 호출하고, `close-guard.ts`의 저장 후 닫기는 `close()`를 호출함. `App.tsx`에서 이 호출의 오류는 catch로 묻힘.
- 예상 증상: X 버튼이나 저장 후 닫기에서 창이 닫히지 않고 메시지도 없음.
- 필요 조치: G10 UAT 3-2/4-a에서 실기로 반드시 확인. 재현되면 Blocker.

### F3. 일반 모드 개발자 정보 노출 (PPTX/DOCX) · Major

- 구분: 기존 요구사항 위반 (일반 모드와 Developer Mode 분리)
- 증상: PPTX/DOCX를 열면 일반 모드에서도 트랜잭션 시작 버튼이 보이고, 누르면 transactionId가 표시됨. 슬라이드 탐색기에 `Rectangle 3 · shape`, `Oval 4 · shape` 같은 내부 라벨. PPTX를 연 상태에서 CSV로 내보내기 메뉴 노출.
- 원인: `App.tsx`가 문서가 열려 있으면 모드와 무관하게 `transaction` prop을 `Toolbar`에 넘기고, `Toolbar.tsx`는 prop만 있으면 컨트롤을 렌더링함 (주석은 개발자 모드 전용이라고 명시).
- 테스트 공백: `tests/e2e/wo-ui-0001-p1.spec.ts`의 금지 문자열 검사에 '트랜잭션'이 있으나 XLSX 화면에서만 실행됨.

### F4. 슬라이드 번호 1 차이 · Major

- 구분: 기존 요구사항 위반 (탐색·상태 표시 정확성)
- 증상: 미리보기 탭 4를 보는데 상태바는 5/5, 탐색기 강조는 다음 슬라이드. 슬라이드 1 표시 시 상태바 2/5.
- 원인: `App.tsx`가 `officeGroup`에 1부터 시작하는 `slide.position`을 저장한 뒤 상태바 표시와 `slides()[officeGroup]` 배열 인덱스에 그대로 사용. 인스펙터 대상도 한 칸 어긋남.

### F5. 매니페스트 데스크톱 패키징 증빙이 후보 빌드와 불일치 · Major (증빙)

- `RELEASE_MANIFEST.json`의 `desktop.packaging`은 2026-12-11 생성 증빙(MSI 3,764,224 B 등)을 가리킴. PO 인계서와 CI run 48943666310의 후보 설치 파일(MSI 3,801,088 B, EXE 3,296,019 B, DMG 3,650,504 B)과 해시·크기가 모두 다름.
- C07 검사와 `tests/core/gate-a6.test.ts`는 증빙 파일 존재만 확인하고 후보 커밋·해시 일치는 확인하지 않음.

### F6. desktop-gui.json 존재만으로 G10 실행·통과 처리 · Major (게이트 로직)

- `build-release-docs.ts`가 desktop-gui.json의 존재 여부(`existsSync`)만으로 `guiExecution=RUN`과 `releaseReady`를 결정함. 파일 내용(스키마, 후보 SHA, 설치 파일 해시, 시나리오별 판정)은 읽지 않음.
- `gate-a6` 테스트는 RUN이면 G10=PASS를 기대하므로 실기 FAIL을 표현할 수 없음. 빈 파일 하나로 릴리스 가능 상태가 될 수 있음.

### F7. C09 실행 기록 SHA 불일치 · Minor

- `c09-release-manifest-20261212.json`의 head 실행 SHA b7b2d47은 PR #48 브랜치 커밋으로 beta에 없음 (beta에는 스쿼시된 ca90f68).
- beta 실행은 e198e3c 기준이며, 검증기가 `--head`와 무관하게 작업 트리 매니페스트를 읽음. 두 기록 모두 현재 beta가 아님.
- 독립 재실행(ca90f68): 9/9 PASS, exit 0. 결과는 맞지만 기록의 출처 표기가 부정확함.

### F8. 패리티 증빙 이월 범위 · Minor

- 패리티·보존 스위트 결과를 501a323에서 이월했는데 런타임 목록에 Workbench가 포함됨. apps/workbench는 그 사이 약 3,300줄이 바뀌었고 불변 조건은 apps를 제외함. Workbench 결과는 이월 대상에서 빼거나 재측정해야 함.

### 관찰 (Finding 아님)

- desktop.yml이 지원 종료 예정인 Node 20 기반 액션을 사용 (CI 경고).
- 파일 열기 실패 메시지가 이후 정상 작업 중에도 상태바에 남음.

## 6. 미구현 신규 기능과 요구사항 위반의 구분

- 요구사항 위반: F1, F2(실기 확인 필요), F3, F4.
- 증빙·프로세스 결함: F5, F6, F7, F8. 제품 기능이 아니라 릴리스 판정의 신뢰성 문제.
- 미구현 신규 기능: 이번 감사 범위에서 결함으로 분류한 항목 없음.

## 7. Release Blocker 목록

1. F1 PPTX 다중 도형 텍스트 덮어쓰기 (Critical, 재현됨)
2. G10 데스크톱 실기 UAT 미실행, 특히 F2 창 닫기 확인 (실기 재현 시 Blocker 확정)
3. F3 일반 모드 개발자 정보 노출 (PPTX/DOCX)

릴리스 전 함께 수정 권고: F4, F5, F6. F6을 고치지 않으면 G10 결과 파일이 생겨도 PASS/FAIL을 신뢰할 수 없다.

## 8. 권고

- **판정: R1.0 보류 (NO-GO).**
- 교정 순서 제안: F1 → F3 → F4 (웹 재검증 가능) → F5·F6 증빙 체계 수정 → 새 후보로 CI 재빌드 → 실기 G10 UAT (F2 포함) → 매니페스트 재생성과 C09 재실행 (현재 beta SHA로 기록).
- 재검증 시 추가 권장 테스트: 같은 슬라이드 다중 도형 편집 후 저장·재열기, PPTX/DOCX 일반 모드 금지 문자열 E2E, 슬라이드 번호 일치 E2E, desktop-gui.json 내용 검증 단위 테스트 (후보 SHA·해시·시나리오 FAIL 반영).
- 교정 발주와 최종 승인은 PO 체계에 위임한다.

## 9. NOT RUN 항목과 사유

| 항목 | 사유 |
|---|---|
| 데스크톱 설치·실행·대화상자·닫기·메모리 | Windows/macOS 실기 없음 |
| CI 아티팩트 내용 검사 | 다운로드에 인증 필요, 공개 다이제스트만 대조 |
| 웹 저장 파일 재열기 왕복 | 다운로드 파일 접근 불가 |
| DOCX 열기·편집·저장 실조작 | 우선순위에서 제외 |
| 390px 모바일 폭 | 브라우저 최소 폭 500px |
| 기존 Playwright·단위 테스트 전체 재실행 | 작업 지시 원칙에 따라 반복하지 않음 |
