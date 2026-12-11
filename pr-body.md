## WO-0001B — XLSX Engine & Static Workbench (Gate B1 전 항목)

기준 `beta` `2bd5d91` (WO-0000A A0 + WO-0001A A1). `main`은 건드리지 않습니다.

### 무엇이 바뀌었나

**브라우저 실제 동작 XLSX 엔진 (B101~B106)**
- `packages/xlsx/src/browser`: fflate ZIP + fast-xml-parser로 OPC 12파트를 직접 조립/해석
  (ExcelJS는 Node 교차 검증용으로만 유지, 브라우저 번들 미포함).
- 실제 `.xlsx` 생성·열기, 시트/셀 조회·읽기/쓰기, 수식+캐시 결과·표시 형식·글꼴/채움·병합·틀 고정·열 너비·탭 색 보존.
- 형식 탐지: 확장자 + ZIP 시그니처 + `[Content_Types].xml` + 주 파트(불일치 코드 포함).
- 저장 안전: `쓰기 → 형식 재검증 → 재개방 → 원본 모델 diff`, 실패 시 원본/현재 문서 불변. 외부 전송 0건(테스트·E2E).

**계약 v0.2.1 정렬 (HANDOFF_TO_B 요청 1·4)**
- `@pkpilot0026/xlsx/session`의 `XlsxDocument`가 `DocumentSession` + `XlsxEngineSurface` 구현.
- A의 `PackagePartStore`·`identityFor`·`revisionOf`·`validateSchema` 재사용. 편집은 **바뀐 시트 파트만** 기록 →
  테마/차트/이미지/customXml 바이트 동일, `revisionAfter === sha256(export)`(CC-05 테스트).
- `partName` 표기 통일, `documentId` 호출자 발급·영속(localStorage), `CancellationSignal` 협조적 취소.

**워크벤치 (B105·B107·B108)**
- 새 워크북 · 열기(파일/드래그&드롭) · 수식 입력줄 · 셀 값/수식 편집 · 실제 `.xlsx` 저장.
- Command Execution Test Panel(명령 10종·이력·결과 JSON).
- **PPTX/DOCX 배선**: alias + 지연 로딩, 슬라이드/구역 + A1 도형·표 인벤토리 트리, 런 텍스트 편집, 저장(변경 없으면 원본 바이트), 새 PPTX/DOCX 생성. B108 = PASS.

**검증 (B109)**
- Vitest **210** (B 87: 브라우저 코덱 19·엔진 22·세션 18·모델 12·ExcelJS 5·오프라인 3·경계 4·스캐폴드 4 / A 123 회귀 없음).
- Playwright **18** (스모크 6 + XLSX 실동작 6 + PPTX/DOCX 6). 열기→편집→저장→**재개방**, 드롭, 형식 거부,
  명령 패널, 외부 요청 0건, PPTX 변경 없는 저장의 SHA-256 동일성.
- **Open XML SDK 스키마 오라클** `npm run qa:ooxml`: 긍정 3건 valid + 부정 통제 invalid.
  이 과정에서 `CT_Font` 자식 순서 위반을 찾아 수정했다(B 산출물만 clean).

**CI (요청 3)**
- `.github/workflows/ooxml-nightly.yml`(웹 세션 커밋): PR·beta 푸시·야간(KST 03:10)에 노드 24로 오라클 실행.

**의존성·락파일 (요청 5)**
- A의 OSS 4종(fflate·fast-xml-parser·pptxgenjs·docx) 위에 추가 OSS 없음. `npm install` → `npm ci` 클린 설치 확인.

### A 소유 영역
`packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/mcp` 무수정.

### 한계 (문서에 명시)
XLSX 시트 파트 내 조건부 서식/데이터 유효성은 모델에 없어 편집 시 사라질 수 있음(`meta.unsupported` 보고),
차트/이미지/테마는 파트 단위 보존. PPTX/DOCX 렌더 프리뷰·A1 `text.find/replace` UI는 다음 Gate.

문서: `docs/engineering-b/wo-0001/{ENGINEERING_REPORT,QA_REPORT,INTEGRATION_REPORT,HANDOFF_TO_A}.md`
