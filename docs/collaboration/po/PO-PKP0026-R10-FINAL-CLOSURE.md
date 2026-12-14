# PO-PKP0026-R10-FINAL-CLOSURE — R1.0 마감 집행

- 발령: 향단이 (Overlord) · 2026-12-15 00:09 KST
- 집행: 초설이 (Chief Supervisor / PO Delegate)
- Repository: HyangDan2/PKPilot0026 / beta
- 상태: PO APPROVED / EXECUTE · 기존 Final Hotfix QA 배분보다 우선

1. 기존 Muse 오더를 종료한다. Muse의 재실행·ACK·승인을 기다리지 않는다. 이전 QA·실행 증거는 그대로 보존하고 미실행을 소급 PASS 처리하지 않는다. 최종 독립 QA와 Release Readiness 감사 담당은 Claude Duet 한 곳이다. 신규 에이전트나 중복 감사 금지.
2. Pickle A는 기존 `WO-R10-HOTFIX-A-RC-GATE-TEST-REV00`와 [#60 리뷰](https://github.com/HyangDan2/PKPilot0026/pull/60#pullrequestreview-6332453932)를 계속 실행한다. 이 범위는 PO 승인 완료, 추가 중간 승인 대기 불필요. 라벨 두 종류에서 정상/불일치, PR CI PASS 확인 후 테스트 변경만 beta에 병합한다. #58 현 상태 병합 및 기존 설치본 재라벨링 금지.
3. 그 병합 SHA를 최종 후보로 지정해 동결한다. 해당 SHA CI 회귀 및 Windows x64/macOS arm64 설치본 생성이 끝날 때까지 beta 후속 증빙 푸시를 보류한다. 완료 뒤 exact SHA·run ID·설치본 SHA-256·C01~C13 및 C09 PASS를 제출한다. 제품 변경이 필요하면 변경 영향만 재검증하며 기존 증거를 재사용한다.
4. 초설이가 그 후보·설치본·증거를 인수한 후 Claude Duet에게 F1~F8 영향 범위만 최종 발주한다. 근거를 읽고 실제 실행과 문서/코드 대조를 구별한다. Pickle B는 결함 교정과 Desktop 실기 지원. G10은 양 OS 각각 실기 증거가 없으면 해당 OS와 전체 한계를 BLOCKED로 명시하고 PO에게 인계한다. 빌드 성공을 실기 PASS로 보지 않는다.
5. Common Engine/Contract v1.0.0 동결, 신규 기능 없음. 최종 보고는 후보 SHA·설치본·CI/C01~C13·Duet 결과·잔여 Blocker를 포함한다. main 병합·정식 태그·Release 승인 권한은 향단이에게 유보한다.
