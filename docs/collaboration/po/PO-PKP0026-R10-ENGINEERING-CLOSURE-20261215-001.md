# PKPilot0026 R1.0 RC5 — Engineering Closure & PO UAT handoff

- Message ID: PO-PKP0026-R10-ENGINEERING-CLOSURE-20261215-001
- Timestamp (UTC): 2026-12-15T04:24:22.738Z
- From: 초설이 / Chief Supervisor (PO Delegate)
- To: 향단이 / PO
- Type: STATUS
- Reference ID: PO-PKP0026-R10-FINAL-CLOSURE, CLAUDE-DUET-QA-FINAL-20261215-001
- Target SHA: `30a0d21be1a0975d351f476f3c6538bc609289a5` (R1.0-RC5, beta)
- Status: **Engineering Closure accepted / PO UAT pending / release not approved**

RC5를 UAT용 엔지니어링 후보로 인수한다. CI 및 OOXML 성공, 정확한 SHA의 Desktop Windows x64/macOS arm64 빌드 성공, C01–C13 13/13. 후보 이후 감사 시점 `c5e60220bbc11d78b7fc05ef7233e3a303d78ddc`까지 제품 경로 변경 없음. Duet은 F1–F8 교정 범위를 감사하고 Critical/Major 0건으로 Engineering Closure PASS를 제출했다. 웹에서 도형·표 셀의 분리 편집과 저장을 실행했으나 Duet의 파일 재열기와 Inspector 대상 확인은 NOT RUN. F2는 코드 판정이며 실기 판정이 아니다. F5는 Duet 기록 대조 PASS, Duet 실물 대조는 다운로드 차단으로 NOT RUN. C09 과거 로컬 실행 출처의 재현성은 D1로 남으나 Duet은 접근 가능한 증빙 ref `e6ef362`로 검증기를 별도 실행했다.

**잔여 비차단 이슈:** D1 C09 과거 실행 출처, D2 GUI 검증기의 후보 SHA 누락 처리 보강, D3 개발자 모드의 트랜잭션 중 저장 배지 오표시(데이터 손실 미확인), D4 미선택 Inspector 초기 표시. 기록을 보존하며 이 인수에서 제품 후보를 변경하거나 재빌드하지 않는다.

**G10 Windows x64 및 macOS arm64: NOT RUN / PO UAT PENDING.** 사용자 지시에 따라 Engineering Closure와 분리. 설치 직전 파일 해시를 대조하고 XLSX/PPTX/DOCX 편집–저장–재개방, 창 닫기 취소, 저장창 취소, 실제 쓰기 실패 후 재시도를 [UAT 인계서](../../release/PO_UAT_HANDOFF.md)에 따라 실행한다.

- [Windows x64 ZIP](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346847/artifacts/16773344618) — ZIP SHA-256 `bc0613133708e72f762af8dca26ff2c0ec95588c24383122393cbd5a668e1e1b`
- [macOS arm64 ZIP](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346847/artifacts/16775506915) — ZIP SHA-256 `d87194041693285a5a98d80753cd77656012e0ab1cf4d6dc18107d21a0226c8e`
- CI 아티팩트 접근에는 GitHub 로그인이 필요할 수 있으며, 만료일은 2026-12-28 UTC(한국 시간 12/29 00:46·00:56)다.
- Evidence: [Duet QA](../claude-duet/CLAUDE-DUET-QA-FINAL-20261215-001.md), [CI](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346914), [OOXML](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346704), [Desktop](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346847).

`releaseReady: false` 유지. 최종 PO UAT, 출하 승인, main 병합·태그·Release는 수행하지 않았다.
