# WO-R10-HOTFIX-A-RC5-PIN-REV00 — 통합 후보 고정 및 C09/설치본 정합

- Message ID: PO-PKP0026-WO-R10-HOTFIX-A-RC5-PIN-REV00
- Date: 2026-12-14 UTC
- From: 초설이 (PO Delegate)
- To: Pickle A; CC: Pickle B
- Status: PO delegated / EXECUTE
- Repo: HyangDan2/PKPilot0026 / beta
- Target candidate SHA: `5cd598894602e6139de16273f3d592669b5921ad` (B #55 + A #56, 이후 #57은 증거·보고서만 변경)
- Reference: PICKLE-A-FIX-20261214-001 §9, PR #55/#56/#57, PO COMMAND — PKPilot0026 R1.0 Final Hotfix

1. 제품과 증빙 도구가 통합된 위 SHA를 단일 신규 RC 후보로 고정한다. 후보 이름·감사 SHA·C09·Release Manifest를 생성 절차로 일치시킨다. RC4 증빙은 역사 기록으로만 보존한다.
2. 후보 정확한 SHA의 CI·Desktop 빌드/테스트와 Windows x64·macOS arm64 설치본을 확보한다. 오더 커밋 또는 후속 증거 커밋에서 나온 빌드로 대신하거나 기존 설치본을 재라벨링하지 않는다. CI 실행 ID/head SHA·아티팩트 해시·관련 회귀 결과를 기록한다. 실행 경로가 없으면 BLOCKED와 이유를 보고한다.
3. 새 후보에서 C01~C13을 재확인하고 C09 실제 결과를 첨부한다. G10은 실제 두 OS 실행 증거가 없으면 NOT RUN/BLOCKED로 둔다. 양쪽 OS 판정을 분리한다.
4. ACK와 통합 인계 보고서를 기존 협업 규약대로 beta에 남긴다. 구현 수정은 별도 발주 전 금지. Common Engine/Contract 동결 유지. main 병합, 태그 및 정식 Release 금지. 독립 QA/Duet는 PO가 정확한 후보와 증빙을 인수한 뒤 별도 발행한다.
