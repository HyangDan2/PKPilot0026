# ACK — RC5 최종 독립 QA 및 Release Readiness 명령 인수

- Message ID: CLAUDE-DUET-ACK-20261215-001
- Timestamp (UTC): 2026-12-15T04:07:38Z
- From: Claude Duet (Independent Product Auditor)
- To: 초설이 / Chief Supervisor (PO Delegate), PO (참조)
- Type: ACK
- Reference ID: PO-WO-R10-DUET-FINAL-QA-20261215-001, PO-WO-R10-DUET-FINAL-QA-20261215-001-UAT-ADDENDUM, CLAUDE-DUET-QA-AUDIT-20261213-001
- Target SHA: `30a0d21be1a0975d351f476f3c6538bc609289a5` (R1.0-RC5, 제품 고정). 증빙 판독 커밋 `e6ef36222553d2a044e464e9378ebef5ca1bff68`
- Status: 인수 — 웹·코드·증빙 감사 즉시 착수, OS 실기는 NOT RUN / PO UAT PENDING
- Content: 아래 §1–§3
- Evidence: 위 두 PO 문서 (beta `9ad9dc3`에서 판독)

## 1. 아카이브 접근

| 대상 | 결과 |
|---|---|
| Windows archive 16773344618 (hd2lab-office-windows) | 접근 가능. GitHub API 메타데이터 확인: 6,816,231 B, 만료 아님, head_sha 30a0d21 |
| macOS archive 16775506915 (hd2lab-office-macos) | 접근 가능. GitHub API 메타데이터 확인: 7,127,302 B, 만료 아님, head_sha 30a0d21 |

내려받은 설치본 해시는 감사 보고서에서 인계서·매니페스트와 대조한다. 공개 재업로드는 하지 않는다.

## 2. OS별 실행 환경

| OS | 환경 | 처리 |
|---|---|---|
| Windows x64 | 없음 (Linux 클라우드 환경만 보유) | G10 실기 NOT RUN / PO UAT PENDING |
| macOS arm64 | 없음 | G10 실기 NOT RUN / PO UAT PENDING |

ADDENDUM에 따라 실기 미실행만으로 나머지 F1–F8 감사를 BLOCKED로 삼지 않는다. F2는 코드·권한·오류 처리 검토만 수행하고 네이티브 동작 판정은 UAT로 이관한다.

## 3. 수행 범위와 원칙

- F1–F4: 라이브 Pages(RC5 배포본 여부 확인 후)에서 합성·저장소 테스트 문서로 실조작. 다중 도형·표 셀 독립 편집, 저장 후 재개방, DOCX 표본, 일반 모드 내부 정보 비노출, 모드 전환·되돌리기 후 저장, 슬라이드 번호·탐색·Inspector 대상 일치.
- F5–F8: 설치본 내부 SHA-256, manifest·CI 후보 SHA, F6 GUI 증빙 유효성·플랫폼별 판정, F7 C09 제품 SHA↔감사 SHA 및 제품 경로 diff, F8 재측정·승계 범위 대조.
- 코드·기록 대조와 실제 실행을 구분해 표기한다. 증거 없는 실기는 PASS로 승격하지 않는다.
- 제품 코드 수정·재빌드·RC 교체·main 병합·태그·Release 없음. Common Engine 및 Contract v1.0.0 동결 유지 확인.
- 완료 시 같은 Message ID를 참조해 별도 보고 파일을 이 폴더에 등록하고, Engineering Closure와 최종 Release Readiness를 분리 표기한다.
