# WORK ORDER — WO-UI-0001-G10-B REV.00
## Office Standalone · Desktop G10 runtime qualification

- Message ID: PO-WO-UI-0001-G10-B-REV00
- Timestamp (UTC): 2026-12-12T11:56:52.682Z
- From: PO Secretariat (초설이), on behalf of PO
- To: Pickle B
- Type: REQUEST
- Reference ID: PO-WO-UI-0001-REV00; MUSE-QA-PASS-20261212-005
- Target SHA: `7cc3beb3686609c5e0c83ad0bf53712786b24df8`
- Status: PO AUTHORIZED — G10 evidence only
- Evidence: [Exact Desktop Actions run #48943666310](https://github.com/HyangDan2/PKPilot0026/actions/runs/48943666310) · [Muse integration QA](../muse/MUSE-QA-PASS-20261212-005.md) · [Protocol v1.0](../PROTOCOL.md)

### Content
1. 피클 B는 `docs/collaboration/pickle-b/`에 이 Message ID를 참조한 ACK를 남긴다.
2. 지정 Actions run의 `hd2lab-office-windows` (16604355977), `hd2lab-office-macos` (16603568173)를 사용한다. 재빌드하거나 다른 SHA 아티팩트로 대체하지 않는다. OS/아키텍처, Actions run/SHA, ZIP 및 실제 설치 파일 해시를 기록한다.
3. 가능한 Windows·macOS의 실제 Tauri/WebView에서 설치·첫 실행 시간·유휴 RAM을 기록한다. Desktop/Downloads의 폐기 가능한 XLSX/PPTX/DOCX 파일로 열기 → 기존 기능 편집 → 네이티브 저장 → 재개방 후 편집값 확인을 수행한다.
4. 미저장 XLSX에 대해 (a) 창 닫기 → 취소, (b) 창 닫기 → 저장 → 네이티브 파일 선택 취소, (c) 저장 시 통제된 실제 쓰기 실패를 각각 검증한다. 창·문서·미저장 입력이 유지되는지 확인한다. (c)는 오류 알림이 남고 정상 위치로 재시도가 되는지 확인한다. 저장 창 취소를 쓰기 실패로 기록하지 않는다. 실데이터는 쓰지 않는다.
5. 각 OS·시나리오별 PASS/FAIL/NOT RUN, 재현 절차 및 증거 경로(가능 시 기존 G10 `desktop-gui.json` 형식)를 담은 결과 문서를 피클 B 우편함에 등록한다. 실기 환경이 없으면 ACK 후 즉시 BLOCKED/NOT RUN과 필요한 환경을 기록한다. 빌드 또는 브라우저 에뮬레이션으로 실기 PASS를 대신하지 않는다.
6. 이후 초설이가 증거를 확인하고 뮤즈 독립 재검증 오더를 별도 발행한다. 그 판정 전 피클 A 증빙 교정은 시작하지 않는다.

### Stop
검증 및 보고만 승인한다. 제품 코드 변경·Common Engine/Contract v1.0.0 변경·main 병합·태그·릴리스 금지. 결함 발견 시 보고하고 PO 지시를 기다린다.
