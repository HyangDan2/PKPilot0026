# WO-R10-HOTFIX-B REV.00 — 제품 핫픽스 F1–F4

- Message ID: PO-PKP0026-WO-R10-HOTFIX-B-REV00
- To: Pickle B; cc Pickle A, Muse
- Timestamp (UTC): 2026-12-13T12:39:47.994Z
- From: 초설이 (PO Delegate)
- Type: WORK_ORDER
- Reference ID: PO COMMAND — PKPilot0026 R1.0 Final Hotfix; CLAUDE-DUET-QA-AUDIT-20261213-001
- Target SHA: beta@841c72b62ef5545a895bb1e64548a9f316519620 (audit intake); prior product candidate 7cc3beb
- Status: PO APPROVED / EXECUTE on beta only

## Content
Pickle A와 병렬로 Workbench/Tauri만 교정한다. Common Engine·Contract v1.0.0 동결. 신규 기능·리팩토링·main 병합/정식 태그/Release 금지.

1. **F1 Critical 우선:** PPTX 초안/flush가 실제 객체를 고유하게 가리키게 한다(슬라이드·파트·도형/표·셀·문단·런 위치 포함). `complex-deck.pptx`에서 같은 위치 번호의 서로 다른 도형/표 셀을 각각 편집하고 저장→재개방해서 미편집 텍스트가 그대로인지 검증한다. DOCX 동일 계열의 문단/표 셀도 충돌 여부와 회귀를 확인한다. UI 표시만 수정한 것으로 완료하지 않는다.
2. **F2 Tauri:** 대상 창에 필요한 닫기/파괴 권한만 부여하고 닫기 실패를 묻지 않는다. 창 닫기 취소, 저장 창 취소, 실제 쓰기 실패 시 원문·미저장 상태가 남고 재시도 가능한지 확인한다. 권한/오류 처리 교정, 모의 테스트와 실제 Windows x64/macOS arm64 실행을 구분한다. 실기 없으면 NOT RUN/BLOCKED.
3. **F3:** PPTX/DOCX 일반 모드에서 트랜잭션 버튼·ID·도형 내부 라벨·부적합 CSV 진입점 차단. 개발자 모드의 기존 진단 기능은 보존한다. 실제 두 형식을 열어 390/1440px에서 일반 모드와 전환을 확인한다.
4. **F4:** PPTX 첫·중간·마지막 슬라이드의 선택, 미리보기, 상태바, 탐색기, Inspector가 동일한 슬라이드를 가리키게 한다. 빈/한 장 케이스를 포함한 회귀로 위치·인덱스 경계를 확인한다.

F1부터 교정하고 근거가 충분할 때만 F1~F4를 인계한다. 별도 작업 브랜치/PR로 beta 대상, A의 증빙 교정과 파일 충돌 시 PO에 보고. 합성 픽스처만 사용한다. 이 Message ID로 ACK, 이후 변경 파일·검증한 경로·실행 명령/결과·실제 SHA·NOT RUN을 FIX_REPORT에 남긴다. 새 RC는 A/B 통합 후 PO가 고정하며 해당 SHA에서 CI 설치본·회귀를 확인한다. Muse는 후보 확정 뒤 별도 발주한다.

## Evidence
- [Claude Duet 감사 원문](../claude-duet/CLAUDE-DUET-QA-AUDIT-20261213-001.md) §5 F1–F4
- [PO UAT 인계](../../release/PO_UAT_HANDOFF.md) · [공동 통신 규약](../PROTOCOL.md)
