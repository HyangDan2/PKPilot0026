# WO-R10-HOTFIX-A REV.00 — 릴리스 증빙 교정 F5–F8

- Message ID: PO-PKP0026-WO-R10-HOTFIX-A-REV00
- To: Pickle A; cc Pickle B, Muse
- Timestamp (UTC): 2026-12-13T12:39:47.994Z
- From: 초설이 (PO Delegate)
- Type: WORK_ORDER
- Reference ID: PO COMMAND — PKPilot0026 R1.0 Final Hotfix; CLAUDE-DUET-QA-AUDIT-20261213-001
- Target SHA: beta@841c72b62ef5545a895bb1e64548a9f316519620 (audit intake); prior product candidate 7cc3beb
- Status: PO APPROVED / EXECUTE on beta only

## Content
Pickle B와 병렬로 릴리스 검증 도구·증빙 교정을 시작한다. Common Engine·Contract v1.0.0 동결, 신규 기능·불필요한 리팩토링 금지. 공식 release/main/태그 금지.

- **F5 후보·설치본 일치:** 새 RC source SHA, Actions run ID/head SHA, OS·아키텍처, artifact ID, 설치본 이름·크기·SHA-256을 하나의 출처에서 매니페스트와 UAT 인계서에 일치시킨다. 검증기가 이전 후보·설치본 누락·digest 불일치를 거부하는 회귀를 추가한다. 과거 증빙은 역사로만 보존한다.
- **F6 GUI 증거 검증:** 파일 존재로 RUN/PASS를 승격하지 않는다. 검증 가능한 스키마, RC SHA·설치본 해시·실행 플랫폼, 시나리오별 판정과 실제 증거를 확인한다. 결측=NOT RUN/BLOCKED, 불일치·잘못된 증거는 오류로 차단, 실기 FAIL은 FAIL로 보존한다. 필수 시나리오 전부가 입증되기 전 `releaseReady=true` 금지. 빈 파일·낡은 SHA·틀린 해시·시나리오 누락·실패·정상 입력을 테스트한다.
- **F7 C09 일치:** 깨끗한 전체 이력 checkout에서 검증 대상 ref의 매니페스트와 파일만 읽도록 한다. 제품 RC SHA와 증빙을 감사한 원격 beta SHA는 별도 필드로 기록한다. `--head`와 작업 트리가 다른 테스트 및 변경 경로 검증, 실제 명령·exit code·stdout·검증 SHA를 함께 제출한다.
- **F8 이월 검증:** 엔진 불변 증거와 Workbench 결과를 분리한다. RC에서 바뀐 UI/Workbench와 영향받은 런타임 패리티는 다시 측정한다. 승계하는 항목은 원본 SHA와 대상 경로의 불변 근거를 남긴다. 재측정 불가면 NOT RUN/BLOCKED.

초기 변경은 자체 작업 브랜치/PR에서 병렬 진행한다. B 교정과 A 도구 변경이 통합된 뒤 PO가 제품 RC SHA를 지정한다. 그 SHA의 CI 설치본으로만 F5/G10/C09 최종 증거를 확정하고, 증빙만 후속 커밋할 때 제품 소스 무변경을 검증한다. 설치본 CI 빌드 성공은 GUI PASS가 아니다. 이 Message ID로 ACK, 이후 변경 파일·검사 명령/결과·자체 diff·정확한 SHA를 FIX_REPORT로 제출한다.

## Evidence
- [Claude Duet 감사 원문](../claude-duet/CLAUDE-DUET-QA-AUDIT-20261213-001.md) §5 F5–F8
- [릴리스 매니페스트](../../release/RELEASE_MANIFEST.json) · [PO UAT 인계](../../release/PO_UAT_HANDOFF.md) · [공동 통신 규약](../PROTOCOL.md)
