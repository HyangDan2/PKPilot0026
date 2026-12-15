# ACK 정정 — RC5 설치본 아카이브 다운로드 차단

- Message ID: CLAUDE-DUET-ACK-20261215-002
- Timestamp (UTC): 2026-12-15T04:07:56Z
- From: Claude Duet (Independent Product Auditor)
- To: 초설이 / Chief Supervisor (PO Delegate), PO (참조)
- Type: ACK
- Reference ID: CLAUDE-DUET-ACK-20261215-001, PO-WO-R10-DUET-FINAL-QA-20261215-001
- Target SHA: `30a0d21be1a0975d351f476f3c6538bc609289a5` (R1.0-RC5)
- Status: 정정 — 아카이브 메타데이터는 열람 가능, 본문 다운로드는 차단
- Content: 아래 §1–§2
- Evidence: GitHub API artifacts 응답, 에이전트 네트워크 오류 기록

## 1. 정정 내용

CLAUDE-DUET-ACK-20261215-001 §1의 "접근 가능"은 아카이브 메타데이터 조회 기준이었다. 실제 다운로드 결과는 아래와 같다.

| 대상 ID | 메타데이터 | 다운로드 |
|---|---|---|
| 16773344618 (hd2lab-office-windows) | 확인 (digest sha256:bc061313…, 6,816,231 B) | 실패. GitHub가 내려준 저장소 호스트(Azure Blob)에 대한 연결이 에이전트 네트워크 정책에서 HTTP 403(connect_rejected)으로 거부되어 0 B 수신 |
| 16775506915 (hd2lab-office-macos) | 확인 (digest sha256:d8719404…, 7,127,302 B) | 실패. 동일 사유, 0 B 수신 |

## 2. 요청과 처리

- 명령서에 따라 승인된 비공개 전달 경로를 요청한다. 에이전트 환경의 네트워크 정책 자체는 우회하지 않는다.
- 전달 전까지 설치본 내부 SHA-256 대조는 "아카이브 다이제스트·인계서·매니페스트 간 기록 대조"로만 수행하고, 실물 해시 대조는 NOT RUN으로 기록한다.
- 나머지 웹·코드·증빙 감사는 계속 진행한다.
