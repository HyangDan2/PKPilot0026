# CORRECTION ORDER — WO-R10-HOTFIX-A RC4 EVIDENCE REV.00

- Message ID: PO-PKP0026-WO-R10-HOTFIX-A-RC4-EVIDENCE-REV00
- Timestamp (UTC): 2026-12-14T00:24:45.517Z
- From: 초설이 (PO Delegate)
- To: Pickle A; cc Muse
- Type: REQUEST
- Reference ID: PO-PKP0026-WO-R10-HOTFIX-A-REV00 · PICKLE-A-FIX-20261213-001 · PO-PKP0026-WO-R10-HOTFIX-MUSE-RC4-REV00
- Target SHA: `beta@a75afafb4ea81049f9d3cc4137a97c559b290e81` (변경 금지)
- Evidence ref: `798a99f138fab356ffe09a1869910c1bc9ecb603`
- Status: AUTHORIZED · ACK REQUIRED

F5/F7 잔여 불일치만 교정하라.

1. [Release Manifest](../../release/RELEASE_MANIFEST.json) 최상단의 `releaseCandidate=R1.0-RC1`과 내부 RC4 표시를 일치시켜라. 후보 단일 출처를 유지하고 생성 문서를 손으로 패치하지 말 것.
2. [기존 FIX_REPORT](../pickle-a/PICKLE-A-FIX-20261213-001.md)의 F7 표·본문에 남은 rc3 참조는 기존 메시지를 덮어쓰지 말고 별도 addendum에서 RC4 C09 원문으로 바로잡아라.
3. 실제 감사한 beta SHA와 증빙을 읽은 ref를 각각 명시하고 전체 이력에서 C01~C13 재실행 기록, 제품 경로 변경 0건과 동일 설치본 run 49177575731을 제출하라. 동일 제품 SHA 재빌드, 별도 제품·계약 변경, 릴리스 지정 또는 releaseReady/G10 승격 금지. 교정에 제품 후보 변경이 필요하면 쓰기 전 BLOCKED로 보고한다.

공동 통신 규약 v1.0에 따라 Pickle A 메일박스에 ACK와 증빙 변경분만 등록하라. Muse 제품 회귀와 병행하며 최종 문서 판정은 교정 후 Muse가 확인한다.
