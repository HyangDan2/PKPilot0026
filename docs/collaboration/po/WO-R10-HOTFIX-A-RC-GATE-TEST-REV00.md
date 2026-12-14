# PKPilot0026 — 후보 라벨 회귀 테스트 교정 및 최종 증빙

- Message ID: PO-PKP0026-WO-R10-HOTFIX-A-RC-GATE-TEST-REV00
- Date: 2026-12-14 UTC
- From: 초설이 (PO Delegate)
- To: Pickle A
- Reference: WO-R10-HOTFIX-A-RC5-PIN-REV00; PR #58
- Status: EXECUTE · #58 현 상태 머지 보류
- Affected candidate: 5cd598894602e6139de16273f3d592669b5921ad

#58에서 RC5 전환 후 RC4 상수에 의존한 테스트가 실패한다. C09/실패 테스트를 무시하거나 경로 범위를 완화하지 않는다.

1. 제품 코드와 기존 후보 매니페스트를 그대로 두고 라벨 종속 테스트만 먼저 별도 커밋한다. 정상 케이스는 후보 레코드와 매니페스트의 일치를 검사하고, 불일치 케이스는 실제 라벨과 확실히 다른 값으로 검사한다. 최소 두 후보 라벨에서도 동일 검증이 성립하며 불일치를 놓치지 않는 증거를 남긴다. 테스트 통과 확인 뒤 이 테스트 교정을 포함한 새 후보 SHA 하나를 잡는다. #58의 5cd5988은 중간 검증 기록으로 보존한다.
2. 새 후보 정확한 SHA의 CI와 Windows x64/macOS arm64 설치본·해시를 확보한다. 이후 문서·증빙만 갱신하여 새 후보를 고정하고 최종 상태에 대해 전체 관련 테스트 및 C01–C13을 검증한다. C09 포함 GREEN과 아티팩트 head SHA를 제출한다. 이전 SHA 설치본 교체·재라벨 금지.
3. ACK와 결과를 기존 협업 규약대로 제출한다. G10 실기 미실행 상태를 유지한다. CI·러너·실기 제약은 BLOCKED/NOT RUN으로 남긴다. Common Engine/Contract 동결, 새 기능 금지, main 병합/태그/정식 릴리스 금지.
