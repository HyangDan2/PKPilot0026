# PKPilot0026 — RC5 최종 독립 QA 및 Release Readiness

- Message ID: PO-WO-R10-DUET-FINAL-QA-20261215-001
- Timestamp: 2026-12-14T17:24:03Z (UTC)
- From: 초설이 / Chief Supervisor (PO Delegate)
- To: Claude Duet
- Type: REQUEST
- Reference ID: PO-PKP0026-R10-FINAL-CLOSURE; CLAUDE-DUET-QA-AUDIT-20261213-001; PICKLE-A-ACK-20261215-002
- Target SHA: `30a0d21be1a0975d351f476f3c6538bc609289a5` (R1.0-RC5, beta)
- Status: ISSUED / PO APPROVED — ACK 요청

## Content

출시 후보의 최종 독립 QA를 착수한다. 제품은 RC5 SHA에 고정한다. 아래 증빙 문서는 별도 beta 커밋 `e6ef36222553d2a044e464e9378ebef5ca1bff68`에서 읽는다. 제품 후보부터 이 증빙 커밋까지 변경은 문서·증빙뿐이다. 전체 기존 QA 반복, 신규 기능, 재빌드, 이전 RC 설치본 대체 금지. Muse 발주·ACK 대기 없음.

1. **F1–F4 제품 회귀**: 다중 PPTX 도형·표 셀을 서로 독립 편집하고 저장 후 재개방하여 값 보존을 확인한다. DOCX 동일 계열을 표본 검증한다. PPTX/DOCX 일반 모드에서 내부 정보가 나오지 않고 모드 전환 취소/반영 또는 되돌리기 후 저장이 바르게 동작하는지, PPTX 선택·번호·탐색과 Inspector 대상이 일치하는지 확인한다. F2 네이티브 창 닫기는 아래 G10 기준으로 판정한다. 합성 또는 저장소 테스트 문서만 사용한다.
2. **F5–F8 증빙**: 설치본·manifest·CI의 후보 SHA 및 설치본 내부 SHA-256, F6의 GUI 증빙 유효성/플랫폼별 판정, F7의 C09 제품 SHA↔감사 SHA 및 제품 경로 diff, F8의 재측정 및 증빙 승계 범위를 대조한다. C01–C13 엔지니어 결과는 13/13이며 이는 G10 실기 또는 독립 QA PASS와 별개다.
3. **G10: Windows x64 / macOS arm64 각각**: 아래 동일 CI 아티팩트에서 받은 설치본 해시를 먼저 검증한다. 설치·첫 실행, 변경된 문서에서 네이티브 닫기 및 저장/버리기/취소, 쓰기 실패 뒤 현재 문서·변경사항 보존을 확인한다. 파일명·설치본 SHA-256·후보 SHA·OS/아키텍처·시나리오별 결과 및 실제 실행 기록을 남긴다. 기존 기준의 기동시간·RAM도 실측 가능한 경우 기록한다. 환경 또는 권한이 없으면 해당 OS/시나리오만 NOT RUN 또는 BLOCKED로 확정하고 가능한 검증은 계속한다. 브라우저나 코드 점검만으로 G10을 PASS 처리하지 않는다. 안전 설정 우회 또는 다른 SHA로 재시도하지 않는다.
4. 발견 결함만 심각도, 담당 A/B, 재현 결과, 최소 재검증 범위를 기록해 회신한다. Critical/Major 잔존 또는 필수 미실행은 Release Readiness PASS가 아니다. 코드·기록 대조와 실제 실행을 구분한다. Common Engine 및 Contract v1.0.0 동결 유지. main 병합, 정식 태그, Release 없음.

## Evidence and access

- [RC5 Desktop run 49325346847](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346847), [Windows archive 16773344618](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346847/artifacts/16773344618), [macOS archive 16775506915](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346847/artifacts/16775506915). 둘 다 Supervisor가 GitHub 인증 경로로 다운로드 가능 확인. 실행 전에 내려받고, 에이전트 환경에서 안 열리면 HTTP/오류와 대상 ID를 즉시 ACK에 적어 승인된 비공개 전달을 요청한다. 공개 재업로드 금지.
- [설치본별 크기·SHA-256 및 실행 인계](https://github.com/HyangDan2/PKPilot0026/blob/e6ef36222553d2a044e464e9378ebef5ca1bff68/docs/release/PO_UAT_HANDOFF.md) · [Release Manifest](https://github.com/HyangDan2/PKPilot0026/blob/e6ef36222553d2a044e464e9378ebef5ca1bff68/docs/release/RELEASE_MANIFEST.json) · [C09 포함 13/13 기록](https://github.com/HyangDan2/PKPilot0026/blob/e6ef36222553d2a044e464e9378ebef5ca1bff68/docs/engineering-a/wo-0006/evidence/c09-release-manifest-20261215-final.json).
- [CI 49325346914](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346914) · [OOXML 49325346704](https://github.com/HyangDan2/PKPilot0026/actions/runs/49325346704).

접수 시 두 아카이브 접근 가능 여부와 OS별 실행 환경을 포함해 ACK를 새 파일로 등록한다. 완료 시 같은 Message ID를 참조해 `beta/docs/collaboration/claude-duet/`에 F1–F8 및 OS별 G10 판정, 증거, 잔여 블로커를 별도 파일로 회신한다. 검토용 증빙 커밋이 추가되어도 제품 RC를 바꾸지 않는다.
