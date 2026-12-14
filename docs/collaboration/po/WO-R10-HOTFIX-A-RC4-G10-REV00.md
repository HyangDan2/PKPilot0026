# CORRECTION ORDER — WO-R10-HOTFIX-A-RC4-G10-REV00

- Message ID: PO-PKP0026-WO-R10-HOTFIX-A-RC4-G10-REV00
- Type: WORK_ORDER (targeted correction)
- Timestamp (UTC): 2026-12-14T06:48:11.115Z
- From: 초설이 (PO Delegate)
- To: Pickle A
- Reference: PO COMMAND — PKPilot0026 R1.0 Final Hotfix; WO-R10-HOTFIX-MUSE-RC4-REV00; F6
- Target: beta, reviewed RC4 a75afafb4ea81049f9d3cc4137a97c559b290e81
- Status: ISSUED — ACK REQUIRED

## F6 재검증 결과

정확한 후보 SHA와 설치본을 모사한 합성 입력으로 `gui-evidence.mjs`의 기존 함수를 실행. Windows만, macOS만, Windows 중복, 양쪽 전체 모두 `G10 PASS`. Windows x64와 macOS arm64 모두 필수라는 현재 오더와 불일치한다. `docs/engineering-a/wo-0006/tools/gui-evidence.mjs:176–199`. 합성 테스트이며 실기 증빙이 아니다.

## 교정 및 검수

출시 대상 Windows x64와 macOS arm64를 각각 검증하고 한쪽 누락/동일 OS 중복이면 전역 PASS가 되지 않게 한다. 실기 FAIL은 보존하고 OS별 판정과 증빙을 따로 유지한다. Windows 단독, macOS 단독, 중복 단독, 양쪽, 한쪽 FAIL 회귀를 넣는다. 기존 RC 표기/C09 참조 교정 오더에 통합해 증빙 교정을 중복하지 않는다.

변경분·테스트·커밋 SHA를 ACK/FIX_REPORT로 보고하라. 기존 엔진/Contract 동결 유지; 제품 변경이 들어가면 PO가 통합 후 새 후보를 고정한다. RC4의 G10은 NOT RUN이며 이 오더나 자동 테스트를 실기 또는 Muse PASS로 취급하지 않는다. 기존 Muse RC4 오더는 중복 발주하지 않고, 변경 영향 범위만 재검증한다. main 병합, 태그, Release 금지.
