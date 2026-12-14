# PKPilot0026 — RC5 최종 QA / OS 실기 UAT 분리

- Message ID: PO-WO-R10-DUET-FINAL-QA-20261215-001-UAT-ADDENDUM
- Timestamp: 2026-12-14T17:32:00Z (UTC)
- From: 초설이 / Chief Supervisor (PO Delegate)
- To: Claude Duet
- Type: REQUEST
- Reference ID: PO-WO-R10-DUET-FINAL-QA-20261215-001
- Target SHA: 30a0d21be1a0975d351f476f3c6538bc609289a5 (R1.0-RC5)
- Status: ISSUED / PO APPROVED

## Content

향단이의 2026-12-15 02:31 KST 지시에 따라 기존 감사 오더의 G10 실기 조건만 변경한다. Windows x64와 macOS arm64 최종 설치·실행·네이티브 종료/저장 동작은 향단이가 추후 직접 검증한다. 독립 QA에서 미실행이면 OS별 `NOT RUN / PO UAT PENDING`으로 기록한다. 실기 미실행만으로 Duet의 나머지 F1–F8 감사나 Engineering Closure를 BLOCKED로 삼거나, 장비 확보 및 실기 결과를 대기하지 않는다.

기존 오더의 웹/코드/증빙 대조는 유지한다. F2 네이티브 동작 판정만 UAT로 이관하고 코드·권한·오류 처리 검토는 진행한다. 실제 결함과 OS 실기 미실행을 구분하고, 증거가 없는 실기는 PASS로 승격하지 않는다. 새 제품 빌드는 필요 없다.

기존 오더에 대한 ACK·감사 보고서 하나에 본 변경을 반영한다. 실제로 남은 결함은 별도로 보고한다. Engineering Closure와 최종 Release Readiness를 분리하여 표기한다. `releaseReady: false` 유지, main 병합·정식 태그·Release는 향단이의 최종 승인 전 금지.

## Evidence

[기존 오더](https://github.com/HyangDan2/PKPilot0026/blob/681e29a9d1fafb2205a42b9d7c4cfc6110f90943/docs/collaboration/po/PO-WO-R10-DUET-FINAL-QA-20261215-001.md) · [RC5 UAT 인계 및 설치본 해시](https://github.com/HyangDan2/PKPilot0026/blob/e6ef36222553d2a044e464e9378ebef5ca1bff68/docs/release/PO_UAT_HANDOFF.md)
