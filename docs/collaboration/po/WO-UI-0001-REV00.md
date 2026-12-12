# WORK ORDER — WO-UI-0001 REV.00
## Office Standalone Safety & UI/UX Revision

- Message ID: PO-WO-UI-0001-REV00
- Timestamp (UTC): 2026-12-12T00:41:52.795Z
- From: PO Secretariat (초설이), on behalf of PO
- To: Pickle B (implementation), Muse (independent QA)
- Technical consultation: Pickle A
- Type: REQUEST
- Reference ID: PO-QA-0002-UI-UX
- Project / Repository: PKPilot0026 / HyangDan2/PKPilot0026
- Baseline / Target SHA: beta@88fd773b6c46bd5cc075b1bbc1ea78337f2e6cb0
- Status: PO APPROVED — P0 GO; P1 HOLD until independent Muse PASS
- Evidence: [Muse UI/UX audit and six mockups](../muse/MUSE-QA-0002-AUDIT-20261212-001.md) · [Live verification addendum](../muse/MUSE-QA-0002-ADDENDUM-20261212-001.md) · [Protocol v1.0](../PROTOCOL.md)

PO 승인: 2026-12-12 09:41 KST. 각 담당자는 자기 송신함에 이 Message ID를 참조한 ACK를 남긴다.

## Phase 1 — P0 Data Loss Prevention

WO-QA-0002의 C01/C02 및 PO 추가 감사 결과를 교정한다.

1. 신규 문서 생성, 파일 열기, 파일 드롭, 창 닫기에 공통 Document Guard를 적용한다.
2. 저장 / 버리기 / 취소 동작을 제공한다.
3. 저장 실패 또는 취소 시 현재 문서와 변경사항을 유지한다.
4. XLSX 저장 결과를 무시하고 Dirty를 해제하는 경로를 교정한다.
5. 저장 실패 알림은 자동 소멸하지 않으며 재시도를 제공한다.
6. 비동기 저장 중 중복 실행, 미적용 입력 및 활성 Transaction에 의한 데이터 유실을 방지한다.
7. 웹과 Tauri의 플랫폼별 종료 제약 및 저장 성공 판정 차이를 명시한다.

Muse의 독립 재검증 PASS 기록이 남아야 Phase 1을 종결하고 Phase 2에 착수한다.

## Phase 2 — P1 Compact Office UI

Muse의 UI/UX 개선 시안 6종을 참조한다.

1. Compact Title Bar 및 아이콘 기반 Toolbar.
2. 좌우 패널 접기와 모바일 Drawer.
3. 일반 사용자 모드와 Developer Mode 분리.
4. 3형식 통합 신규 문서 메뉴.
5. PPTX/DOCX 화면 맞춤 및 Zoom.
6. 저장 상태, 오류 알림, 상태바 개선.
7. 기존 편집 기능의 표준 단축키 연결.
8. HD2Lab 테마 및 접근성 대비비 개선.

### 검수 기준
- 1440px에서 패널 접힘 시 문서 영역 폭 90% 이상.
- 390px에서 새 문서, 열기, 저장, 패널 닫기 접근 가능.
- 모바일 툴바 2줄 이내.
- 일반 모드에서 개발자 내부 정보 비노출.
- 기존 엔진 및 사용자 기능의 회귀 결함 0건.

## Phase 3 — Independent QA

Muse는 다음 사항을 독립적으로 검증한다.

- P0 전체 시나리오 및 실패 주입.
- 3형식 × 2화면 크기 × 2테마, 총 12개 화면 조합.
- 실제 문서 열기, 기존 편집 기능 실행, 저장, 재개방.
- 가능한 환경에서 실제 Tauri 실행.
- 기존 테스트 및 원본 보존 회귀 검증.

NOT RUN 항목은 실제 실행 증거 없이 PASS로 변경하지 않는다. P0 재검증은 Phase 2 착수 전에 수행하고, Phase 3에서는 통합 회귀를 확인한다.

## Scope Restrictions

- Common Engine 및 Contract v1.0.0 동결 유지.
- 문서 직접 편집 신규 개발 금지.
- 신규 기능 및 계약 변경은 별도 PO 승인 필요.
- 기존 공동 통신 규약 v1.0 준수.
- main 병합 및 Release 금지.
