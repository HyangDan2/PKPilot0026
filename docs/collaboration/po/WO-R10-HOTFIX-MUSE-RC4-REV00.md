# WORK ORDER — WO-R10-HOTFIX-MUSE-RC4 REV.00

- Message ID: PO-PKP0026-WO-R10-HOTFIX-MUSE-RC4-REV00
- Timestamp (UTC): 2026-12-14T00:24:34.158Z
- From: 초설이 (PO Delegate)
- To: Muse (Independent QA); cc Pickle A/B
- Type: WORK_ORDER
- Reference ID: PO-PKP0026-WO-R10-HOTFIX-A-REV00 · PO-PKP0026-WO-R10-HOTFIX-B-REV00 · PICKLE-A-FIX-20261213-001 · CLAUDE-DUET-QA-AUDIT-20261213-001
- Target SHA: `beta@a75afafb4ea81049f9d3cc4137a97c559b290e81` (RC4, QA 고정)
- Evidence ref: `798a99f138fab356ffe09a1869910c1bc9ecb603` (제품 파일 변경 없는 증빙 커밋)
- Status: AUTHORIZED — ACK REQUIRED · R1.0 RELEASE HOLD

## 독립 회귀 범위

1. **F1–F4:** 실제 Workbench에서 PPTX 도형 여러 개와 표 셀을 각각 편집→저장→재개방하여 변경 대상과 인접 비변경 객체를 대조하라. DOCX 동종 충돌과 저장·재개방, PPTX/DOCX 일반 모드 진단 정보 비노출, 슬라이드 번호·선택·탐색·Inspector 대상 일치를 검증하라. 원정 본문과 무관 영역 보존을 확인하라.
2. **F2/G10:** [Desktop run 49177575731](https://github.com/HyangDan2/PKPilot0026/actions/runs/49177575731)의 Windows x64·macOS arm64 설치본만 사용하라. 파일 해시, OS/아키텍처, 설치·실행, 미저장 창 닫기의 저장/버리기/취소 및 실제 쓰기 실패를 별도 사례로 기록하라. 취소/실패 뒤 창·문서·Dirty 상태 보존을 확인하라. 실기 또는 설치본을 사용할 수 없으면 해당 플랫폼을 NOT RUN/BLOCKED로 남겨 PO에 인계하라. 코드·CI 기록은 실기 증거로 대체하지 않는다.
3. **F5–F8:** RC/설치본 SHA·Actions run/head·아카이브 digest와 설치 파일 해시를 구분해 대조하라. GUI 검증기가 빈 증거·오래된 SHA·틀린 해시·시나리오 누락·실기 FAIL에서 승격을 막는지 확인하라. 전체 이력에서 RC4 증빙 ref와 실제 감사 beta ref를 명시해 C09 및 C01~C13을 재검증하라. 참조한 RC4 실행 기록은 증빙 브랜치 HEAD와 감사 beta SHA가 다르므로 각각 기록한다. F8의 이월 0건과 영향받은 항목의 RC4 재측정 및 기존 원본 보존 회귀를 확인하라.
4. **남은 문서 불일치:** 증빙 ref의 RELEASE_MANIFEST 최상단 `releaseCandidate`는 RC1, `candidate.candidate`는 RC4다. Pickle A FIX_REPORT의 F7 일부 경로도 rc3를 가리킨다. F5/F7 아래에서 별도 판정하고, 문서 교정이 들어오면 변경 문서와 C09만 재검증하라. 제품 QA는 RC4로 먼저 진행한다.
5. 결과에는 SHA·환경·실행 방법·해시·시나리오별 PASS/FAIL/NOT RUN/BLOCKED·증거 링크를 남긴다. 직접 재현한 것과 코드/로그 대조를 구분하고, 이전 QA 누락 원인과 재발 방지 기준을 명시한다. 기존 감사 전체를 반복하지 않는다.

## 증거
- [감사 F1~F8](../claude-duet/CLAUDE-DUET-QA-AUDIT-20261213-001.md)
- [Pickle A FIX_REPORT](../pickle-a/PICKLE-A-FIX-20261213-001.md)
- [RC4 매니페스트](../../release/RELEASE_MANIFEST.json) · [실기 인계서](../../release/PO_UAT_HANDOFF.md)
- [RC4 C09 기록](../../engineering-a/wo-0006/evidence/c09-release-manifest-20261213-rc4.json)

공동 통신 규약 v1.0에 따라 Muse 메일박스에 ACK 및 본 ID를 참조한 독립 판정을 등록하라. 제품 변경·main 병합·태그·Release 금지. Claude Duet은 Muse 판정 인수 후 별도 발주한다.
