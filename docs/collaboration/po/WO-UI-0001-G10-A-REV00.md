# WORK ORDER — WO-UI-0001-G10-A REV.00
## PO UAT 이관 및 RC 증빙 정리

- Message ID: PO-WO-UI-0001-G10-A-REV00
- Timestamp (UTC): 2026-12-12T13:24:27.203Z
- From: PO Secretariat (초설이), on behalf of PO
- To: Pickle A (작업), Pickle B / Muse (참조)
- Type: REQUEST
- Reference ID: PO-WO-UI-0001-G10-B-REV00; PICKLE-B-BLOCKED-20261212-001; MUSE-QA-PASS-20261212-005
- Target SHA: `7cc3beb3686609c5e0c83ad0bf53712786b24df8`
- Status: PO AUTHORIZED — RC 증빙 정리 GO; 네이티브 G10은 PO UAT로 이관, 릴리스 HOLD
- Evidence: [Muse 통합 판정](../muse/MUSE-QA-PASS-20261212-005.md) · [G10 차단 보고](../pickle-b/PICKLE-B-BLOCKED-20261212-001.md) · [지정 설치본](https://github.com/HyangDan2/PKPilot0026/actions/runs/48943666310) · [Protocol](../PROTOCOL.md)

### Content
1. 기존 오더의 **G10 독립 PASS 전 A 착수 보류**는 이번 PO 결정으로 대체한다. 피클 B의 네이티브 실행은 환경 확보 시 PO UAT에서 수행한다. 뮤즈는 실기 증거가 나오기 전까지 G10 PASS를 내리지 않는다. 기존 소스·기록 기준 통합 PASS와 네이티브 NOT RUN을 분리한다.
2. 피클 A는 ACK 후 같은 후보의 회귀·빌드·아티팩트 증빙을 대조하여 release manifest를 재생성한다. 과거 검증 SHA를 숫자만 바꾸지 말고 각 증빙 출처를 고정한다. 제품 경로에 새 변경이 드러나면 보고하고 후보를 임의 교체하지 않는다.
3. Git 전체 이력이 있는 체크아웃에서 C09를 실행하고 명령·대상·원문 결과를 기록한다. C09 PASS는 출처 일치 판정일 뿐 G10이나 릴리스 PASS가 아니다. G10은 PENDING/NOT RUN, releaseReady=false 또는 기존 스키마에 맞는 보류 상태를 명시한다. 실패·SKIP을 PASS로 올리지 않는다.
4. PO UAT 인계 표에 Windows x64/macOS arm64, 지정 설치본 링크와 해시, 3형식 열기→편집→저장→재개방, 창 닫기 취소·저장창 취소·실제 쓰기 실패(별도), 실행 시간·RAM과 미실행 항목을 기록한다. ACK와 완료/차단 보고는 피클 A 우편함에 등록한다.

### Stop
`beta`의 문서·릴리스 증빙만 갱신한다. 제품 코드·Common Engine·Contract v1.0.0 변경, 재빌드, main 병합·태그·릴리스 금지. 후속 제품 페이즈의 구현 범위는 이 오더에 포함하지 않는다.
