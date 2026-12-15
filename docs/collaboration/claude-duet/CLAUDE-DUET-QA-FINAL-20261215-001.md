# RC5 최종 독립 QA 회신 — F1–F8 재검증 · G10 · Release Readiness

- Message ID: CLAUDE-DUET-QA-FINAL-20261215-001
- Timestamp (UTC): 2026-12-15T04:21:18Z
- From: Claude Duet (Independent Product Auditor)
- To: 초설이 / Chief Supervisor (PO Delegate), PO (참조)
- Type: QA_FINDING
- Reference ID: PO-WO-R10-DUET-FINAL-QA-20261215-001, PO-WO-R10-DUET-FINAL-QA-20261215-001-UAT-ADDENDUM, CLAUDE-DUET-ACK-20261215-001, CLAUDE-DUET-ACK-20261215-002, CLAUDE-DUET-QA-AUDIT-20261213-001
- Target SHA: `30a0d21be1a0975d351f476f3c6538bc609289a5` (R1.0-RC5, 제품 고정)
- Evidence SHA: `e6ef36222553d2a044e464e9378ebef5ca1bff68` (증빙 열람 기준), 감사 ref `origin/beta@f727f1ea04c8`
- Status: Engineering Closure PASS (Duet 관점) · Release Readiness NOT PASS (G10 PO UAT PENDING, 후보 AWAITING_PO)
- Content: 아래 §0–§6
- Evidence: §1 명령 출력, §2 웹 실행 기록, §5 결함 재현

## 0. 결론

| 구분 | 판정 | 근거 |
|---|---|---|
| F1–F8 | 8건 모두 해소. Critical/Major 잔존 0건 | §2, §3 |
| G10 Windows x64 | `NOT RUN / PO UAT PENDING` | 실기 환경 없음. ADDENDUM에 따라 향단이 UAT로 이관 |
| G10 macOS arm64 | `NOT RUN / PO UAT PENDING` | 동일 |
| **Engineering Closure** | **PASS** (Duet 관점) | 코드·증빙·웹 재현 범위에서 F1–F8 재발 없음. 잔여 결함은 Minor 이하 4건(§5) |
| **Release Readiness** | **NOT PASS** | 필수 G10 실기 미실행(PO UAT 대기), 후보 지정 AWAITING_PO, 설치본 실물 해시 대조 NOT RUN |

`releaseReady: false` 유지. main 병합, 정식 태그, Release는 하지 않았다. 제품 코드, 매니페스트, 증빙 파일은 수정하지 않았다. 이 회신과 ACK 2건만 `docs/collaboration/claude-duet/`에 추가했다.

## 1. 기록·코드 대조 (실행 아님)

| 항목 | 결과 |
|---|---|
| 독립 검증기 `node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs --ref e6ef362 --audit origin/beta` | C01–C13 **13/13 PASS**, exit 0 (감사 ref f727f1e) |
| 제품 경로 diff `30a0d21..e6ef362` (packages, apps, adapters, scripts, fixtures, tests, 루트 설정) | 변경 0건 |
| `packages/contracts` | 동결 커밋 27327f0 이후 변경 0건 (Contract v1.0.0 동결 유지) |
| 매니페스트 | `releaseReady: false`, blockers `G10 PENDING_B`, `CANDIDATE AWAITING_PO`, gateSummary pass 14 · pendingB 1 |

C01–C13 13/13은 매니페스트 정합성 판정일 뿐이며 G10 판정이나 QA PASS와 별개다.

## 2. F1–F4 제품 회귀 (실제 실행)

실행 환경: 공개 배포본 https://hyangdan2.github.io/PKPilot0026/ (Chromium, 에이전트 원격 브라우저). 배포본의 제품 트리는 RC5와 동일(30a0d21 이후 제품 경로 변경 0). 데스크톱 설치본이 아니므로 네이티브 동작은 포함하지 않는다. 문서는 저장소 픽스처만 사용했다.

| 시나리오 | 문서 | 결과 |
|---|---|---|
| 서로 다른 도형 2개 독립 편집 후 저장 | `complex-deck.pptx` 슬라이드 1 | 텍스트 1 → "RC5 감사 편집 A", 텍스트 2 → "RC5 감사 편집 B". 각각 독립 반영, 저장 성공(다운로드, 저장됨) |
| 표 셀 2개 독립 편집 후 저장 | `golden/03-table.pptx` | R1C1 "CELL-X", R3C3 "CELL-Y"만 변경, 저장 28.6 KB |
| DOCX 표 셀 2개 독립 편집 후 저장 | `golden/03-table.docx` | (2,2) "DOC-X", (5,4) "DOC-Y"만 변경, 저장 36.4 KB |
| 일반 모드 내부 정보 미노출 (F3) | PPTX, DOCX | 트랜잭션 버튼, 런 주소(p/r), 문서 ID, sha256, Gate 목록 미노출. 도형은 "도형 3" 등 사용자 라벨 |
| 슬라이드 번호·탐색 일치 (F4) | `complex-deck.pptx` | 슬라이드 4 선택 시 탐색기 강조와 상태바 4/5 일치, 슬라이드 1은 1/5 |
| 모드 전환 게이트: 전환하지 않음 | DOCX, 트랜잭션 중 편집 | 대화상자 표시, 개발자 모드·트랜잭션·편집 유지 |
| 모드 전환 게이트: 되돌리고 일반 모드로 | 동일 | 편집이 시작 시점으로 복구, 이전 저장분(DOC-X/DOC-Y) 유지, 저장 성공 |
| 모드 전환 게이트: 반영하고 일반 모드로 → 실행 취소 → 저장 | 동일 | 반영 후 일반 모드, 실행 취소로 복구, 저장 성공 |

PASS (웹 범위). 미실행: 저장 파일을 다시 열어 확인하는 단계(에이전트 브라우저의 다운로드 파일에 접근할 수 없음), 개발자 모드 Inspector 대상 일치의 PPTX UI 확인.

## 3. F1–F8 판정

| ID | 담당 | 판정 | 확인 방식 | 비고 |
|---|---|---|---|---|
| F1 런 키 충돌 | B | 해소 | 코드(`officeRunKey`에 도형 ID·셀 포함) + 실제 실행(§2) | 재열기 대조는 NOT RUN |
| F2 데스크톱 닫기 권한 | B | 코드 해소 · 실기 `NOT RUN / PO UAT PENDING` | 코드·권한·오류 처리만 점검 | `capabilities/default.json`에 `core:window:allow-close`, `core:window:allow-destroy` 추가. `App.tsx` 닫기 실패 시 `closeFailureMessage` 알림. 네이티브 동작은 향단이 UAT |
| F3 일반 모드 진단 노출 | B | 해소 | 실제 실행(§2) | |
| F4 슬라이드 번호 | B | 해소 | 실제 실행(§2) | |
| F5 후보·설치본 단일 출처 | A | 기록 대조 PASS · 실물 해시 NOT RUN | 매니페스트, PO_UAT_HANDOFF, 후보 스냅샷, GitHub API 아티팩트 다이제스트·크기 일치 | 아카이브 본문 다운로드가 에이전트 네트워크 정책에서 403으로 차단(ACK-002). 설치본 내부 SHA-256은 실물로 확인하지 못함 |
| F6 GUI 증빙 유효성·OS별 판정 | A | 해소 | 검증 함수에 적대적 입력 7종 실행 | 없음→NOT_RUN, 빈 파일·한 OS만·낡은 SHA·잘못된 해시→BLOCKED, 양 OS PASS→PASS, macOS FAIL→FAIL. G10은 PASS일 때만 PASS. Minor 보강점 §5 D2 |
| F7 제품 SHA와 감사 SHA 분리 | A | 해소 (Minor 잔여) | C09 기록 대조 | productRcSha 30a0d21, auditedBetaSha d942f76 분리. 실행 출처 SHA가 beta에 없는 커밋(§5 D1) |
| F8 재측정·이월 범위 | A | 해소 | 매니페스트 대조 | 9개 스위트 모두 후보에서 측정(CI 49325346914, OOXML 49325346704), 이월 0건 |

## 4. G10 OS별

| OS | 판정 | 내용 |
|---|---|---|
| Windows x64 | `NOT RUN / PO UAT PENDING` | 대상 설치본: MSI `HD2Lab Office_1.0.0_x64_en-US.msi` (ddc10dbb…), EXE `HD2Lab Office_1.0.0_x64-setup.exe` (b3bd8184…). 설치·첫 실행·네이티브 닫기·저장/버리기/취소·쓰기 실패 보존 미실행 |
| macOS arm64 | `NOT RUN / PO UAT PENDING` | 대상 설치본: DMG `HD2Lab Office_1.0.0_aarch64.dmg` (21406e84…). 동일 시나리오 미실행 |

브라우저 실행이나 코드 점검으로 G10을 PASS 처리하지 않았다. 다른 SHA로 재시도하지 않았다.

## 5. 발견 결함 (Critical 0 · Major 0 · Minor 3 · Trivial 1)

| ID | 심각도 | 담당 | 내용 | 재현 | 최소 재검증 범위 |
|---|---|---|---|---|---|
| D1 | Minor | A | C09 최종 기록(`evidence/c09-release-manifest-20261215-final.json`)의 `environment.headSha`·`verifiedRefSha`가 `d1332fad7ac0…`로, beta에 없는 커밋(PR #62 병합 전 브랜치 헤드로 추정). 실행 출처를 beta에서 재현할 수 없다 | `git cat-file -t d1332fa` → `Not a valid object name` | C09 기록만 beta 커밋 기준으로 재생성 또는 주석 보강. 제품 영향 없음 |
| D2 | Minor | A | `gui-evidence.mjs` 97–104행: 후보에 `sourceSha`가 없으면 낡은 SHA 검사를 건너뛴다. 또 `desktop-gui.json`의 설치본 SHA-256은 자기 신고값이라 실물 대조가 아니다 | 코드 열람. 현재 후보 스냅샷에는 sourceSha가 있어 실제로는 통과 경로 아님 | sourceSha 누락 시 BLOCKED 처리 단위 테스트 1건. UAT 기록 시 설치본 해시를 직접 계산해 기입 |
| D3 | Minor | B | 개발자 모드에서 트랜잭션이 열린 채 편집이 화면에 반영되면 저장 상태 표시가 "저장됨"으로 바뀌는 경우가 있다. 마지막 저장본과 다른데도 저장된 것처럼 보인다 | DOCX에서 트랜잭션 시작 → 런 2 편집(Enter): 1회차는 편집 직후, 2회차는 모드 전환 대화상자가 뜬 시점에 상단 배지 "저장됨", 미리보기는 편집 반영 (2회 모두 관찰) | 표시만의 문제. 이탈 경로는 `evaluateGuard`가 `transactionActive`로 차단하므로 데이터 손실 경로는 확인되지 않음. 저장 상태 표시 계산(`dirtyNow`)에 트랜잭션 반영분 포함 여부만 확인 |
| D4 | Trivial | B | DOCX 개발자 모드 검사기 "선택 객체"가 선택이 없는데 "이미지 · 파트(빈 값) · 편집 지원하지 않음"을 표시 | `03-table.docx` 열기 → 개발자 모드 켜기 | 검사기 기본 선택 상태 표시만 |

F1–F8 재발이나 새 Critical/Major는 발견하지 못했다.

## 6. 잔여 블로커 (Release Readiness)

1. G10 Windows x64, macOS arm64 실기: 향단이 PO UAT 대기.
2. 후보 지정: `CANDIDATE AWAITING_PO`.
3. 설치본 실물 SHA-256 대조: 아카이브 다운로드 차단으로 NOT RUN. PO UAT에서 설치 직전 직접 계산해 인계서 값과 대조하면 해소된다.

Release 승인은 PO 체계에 위임한다.
