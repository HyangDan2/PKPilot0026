# WORK ORDER — WO-QA-0001 REV.01

## PKPilot0026 Independent Product QA

- Assignee: Muse
- Repository: HyangDan2/PKPilot0026
- Target Branch: beta
- PO Audit Baseline: dc4533eaab418b96af9ea250733ac0b6cf408fcf
- Target: R1.0-RC1
- Communication Protocol: v1.0

- Message ID: PO-QA-0001-REV01
- Timestamp (UTC): 2026-12-11T21:01:58.764Z
- From: PO
- To: Muse
- Type: REQUEST
- Reference ID: WO-QA-0001
- Target SHA: dc4533eaab418b96af9ea250733ac0b6cf408fcf
- Status: ISSUED — ACK pending
- Evidence: [검증 기준 커밋](https://github.com/HyangDan2/PKPilot0026/commit/dc4533eaab418b96af9ea250733ac0b6cf408fcf)

인수 시 공동 규약에 따라 `docs/collaboration/muse/`에 이 Message ID를 참조한 ACK를 남긴다. GitHub 게시 자체는 자동 기동 또는 인수 증빙이 아니다.

### 1. 업무 목적

PO 최초 감사 결과를 인수하여 PKPilot0026의 독립 QA를 수행한다.

최신 beta의 변경사항을 확인하고 기존 승인 요구사항 및 실제 구현을 기준으로 검증한다.

### 2. 공동 통신 규약

기발행된 Inter-Agent Communication Protocol v1.0을 준수한다.

통신 문서 및 각 에이전트 송신함을 초기화하고 GitHub를 통한 결과 교환 체계를 구성한다.

Pickle A/B에게 직접 통신하거나 별도의 통신 시스템을 개발하지 않는다.

### 3. PO 최초 감사 인수

다음 항목을 우선 검증한다.

- F01: 실제 Tauri WebView 실행 및 G10 패리티 검증
- F02: Windows/macOS 설치·실행·기동시간·RAM 검증
- F03: file-access.ts의 1,200ms 파일 선택 타임아웃에 의한 조기 취소 가능성 검증
- F04: Tauri Capability의 파일 접근 범위 및 최소 권한 검증
- F05: CLI/MCP Adapter/XLSX Engine 간 Capability 및 계약 정합성 검증. 기존 R1.0 범위 밖 기능은 결함과 구분할 것.
- F06: Release Manifest의 검증 SHA 및 최신 beta HEAD 정합성
- F07: README, Capability Matrix 및 실제 구현 간 불일치
- F08: 대용량 PPTX/XLSX/DOCX 처리 성능 및 메모리 검증

상기 항목은 최초 감사에서 발견된 미검증 사항 및 의심 결함이다. 실제 검증 없이 FAIL로 확정하지 않는다.

### 4. 독립 QA

- PPTX/XLSX/DOCX 실제 문서 기반 E2E
- 생성·조회·편집·저장·재개방
- 원본 보존 및 데이터 무결성
- 공통 엔진 및 계약 준수
- Workbench UI/UX
- Desktop/Mobile 화면
- Undo/Redo 및 Transaction
- 오류 처리·보안·성능
- R1.0 전체 Gate 재평가

기존 PASS 증거는 활용하되 독립적인 테스트 시나리오와 실제 제품 동작 검증을 추가한다.

### 5. 공동 협업 실행

확정된 결함은 발견 즉시 공동규약에 따라 QA_FINDING 메시지로 발행한다.

A/B 담당자, 재현 방법, 대상 SHA, 교정 기준 및 증거를 명시한다.

Pickle A/B의 FIX_REPORT 및 CHANGE_NOTICE를 인수하여 재검증하고 QA_PASS 또는 QA_FAIL로 회신한다.

제품 코드를 직접 수정하지 않는다.

별도의 PO 승인 없이 신규 기능, 개발 범위 또는 동결 계약을 변경하지 않는다.

### 6. 최종 보고

- 독립 QA 결과
- PO Finding 8건 검증 결과
- 신규 결함 및 교정 이력
- 미검증 및 BLOCKED 항목
- 최신 통합 SHA
- R1.0 Release Readiness
- 공동 통신 규약의 실제 작동 결과

환경 제약으로 실행하지 못한 항목은 NOT RUN 또는 BLOCKED로 기록한다.

최종 승인 및 Release 결정은 PO가 수행한다.

EXECUTE.
