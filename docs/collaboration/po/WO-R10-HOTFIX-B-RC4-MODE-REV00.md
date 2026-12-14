# CORRECTION ORDER — WO-R10-HOTFIX-B-RC4-MODE-REV00

- Message ID: PO-PKP0026-WO-R10-HOTFIX-B-RC4-MODE-REV00
- Type: WORK_ORDER (targeted correction)
- Timestamp (UTC): 2026-12-14T06:48:09.215Z
- From: 초설이 (PO Delegate)
- To: Pickle B
- Reference: PO COMMAND — PKPilot0026 R1.0 Final Hotfix; WO-R10-HOTFIX-MUSE-RC4-REV00; F3
- Target: beta, reviewed RC4 a75afafb4ea81049f9d3cc4137a97c559b290e81
- Status: ISSUED — ACK REQUIRED

## F3 재검증 결과

공개 Workbench에서 새 PPTX → 개발자 모드 ON → 트랜잭션 시작 → 개발자 모드 OFF → 저장. 일반 모드에서 제어는 사라지지만 열린 트랜잭션 때문에 저장이 막히고, 전환 직후 상태바에 내부 트랜잭션 ID가 남는다. `apps/workbench/src/App.tsx:602–623, 986–996, 2005–2067`.

## 교정 및 검수

편집을 암묵적으로 커밋하거나 버리지 말 것. 활성 트랜잭션 중에는 사용자에게 먼저 커밋/취소를 안내하고 모드 전환을 막거나, 동등하게 안전한 명시적 종료 절차를 제공한다. PPTX/DOCX 모두에서 편집 중 DEV→STANDARD 전환, 취소/커밋 경로, ID 비노출, 이후 저장·재개방을 변경분 회귀에 추가한다.

변경분·테스트·커밋 SHA를 ACK/FIX_REPORT로 보고하라. 기존 엔진/Contract 동결 유지; 제품 변경이 들어가면 PO가 통합 후 새 후보를 고정한다. RC4의 G10은 NOT RUN이며 이 오더나 자동 테스트를 실기 또는 Muse PASS로 취급하지 않는다. 기존 Muse RC4 오더는 중복 발주하지 않고, 변경 영향 범위만 재검증한다. main 병합, 태그, Release 금지.
