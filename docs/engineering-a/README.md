# docs/engineering-a — Pickle A 엔지니어링 문서

**소유: Pickle A**

| 워크오더 | 문서 | 상태 |
| --- | --- | --- |
| WO-0000A — Foundation & OSS Selection | [`wo-0000/ENGINEERING_REPORT.md`](./wo-0000/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0000/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0000/HANDOFF_TO_B.md) | **Gate A0 PASS** (계약 v0.2.0) |
| WO-0001A — Common Engine & PPTX PoC | [`wo-0001/ENGINEERING_REPORT.md`](./wo-0001/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0001/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0001/HANDOFF_TO_B.md) | **Gate A1 PASS** (계약 v0.2.1) |
| WO-0002A — DOCX / PPTX Object Control | [`wo-0002/ENGINEERING_REPORT.md`](./wo-0002/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0002/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0002/HANDOFF_TO_B.md) | **Gate A2 PASS** (계약 v0.3.0) |
| WO-0003A — Advanced Object Control & Transaction | [`wo-0003/ENGINEERING_REPORT.md`](./wo-0003/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0003/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0003/HANDOFF_TO_B.md) | **Gate A3 PASS** (계약 v0.4.0) |
| WO-0004A — Document Fidelity & Reliability | [`wo-0004/ENGINEERING_REPORT.md`](./wo-0004/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0004/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0004/HANDOFF_TO_B.md) | **Gate A4 PASS** (계약 v0.4.0 + `signatureParts`) |
| WO-0005A — Runtime Parity & Headless Execution | [`wo-0005/ENGINEERING_REPORT.md`](./wo-0005/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0005/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0005/HANDOFF_TO_B.md) | **Gate A5 PASS** (계약 v0.5.0, 패리티 16/16) |
| WO-0006A — Engine Closure & Release Handoff | [`wo-0006/ENGINEERING_REPORT.md`](./wo-0006/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0006/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0006/HANDOFF_TO_B.md) | **Gate A6: 14 PASS · 1 PENDING_B(G10)** (계약 v1.0.0 동결, 77함수, G04는 B WO-0004B 수정 후 PASS) |

## 현재 상태

- 공용 계약: `@pkpilot0026/contracts` **v1.0.0 (rc-frozen, 2026-12-11)** — 12개 영역 + `PartStore`·
  `XlsxEngineSurface`·`OfficeEngine`, Stable Object Reference 수명주기, `CommandResult`,
  Transaction/History/Batch, `RuntimeAdapter`·Headless 보고·패리티 관측·함수 manifest 타입.
  동결 기록은 `packages/contracts/src/freeze.ts`(영역 10·정본 소스·변경 정책).
- 공용 커널: `@pkpilot0026/core`의 `DocumentKernel` — 스키마 선검증·낙관적 잠금·실패 롤백·변경 파트·
  콘텐츠 주소 리비전 + Undo/Redo 스택·트랜잭션 관리자·배치 실행·참조 장부. PPTX·DOCX가 같은 커널을 쓴다.
- 엔진: `@pkpilot0026/{pptx,docx}` — 슬라이드·도형·표·노트·그림에 더해 레이아웃 placeholder, 차트 시리즈/제목,
  DOCX 머리글/바닥글 생성·다단·페이지 번호, 템플릿 치환, 배치·트랜잭션·참조 수명주기.
- 생성 경로: `@pkpilot0026/pptx/create`(`pptxgenjs`), `@pkpilot0026/docx/create`(`docx`, 결정론적 시각 정규화).
- headless: `apps/cli`의 `hd2lab-office` 20명령 — `catalog`·`functions`·`manifest`·`schema`·`tools`·`inspect`·
  `export`·`slides`·`find`·`replace`·`exec`·`refs`·`resolve`·`check`·`capability`·`layout`·`chart`·`template`·`batch`·`tx`·`create`.
- 런타임: `adapters/node`(`RuntimeAdapter`, 파일 IO·오류 매핑) · `adapters/mcp`(Agent 도구 74개·호출 경로).
  패리티 증거 [`wo-0005/evidence/parity.json`](./wo-0005/evidence/parity.json) — Node·Chromium 페이지·Web Worker·Workbench 4런타임 동일.
- 픽스처: `fixtures/pptx`(복합 61파트·기본 58파트, **스키마 valid**), `fixtures/docx`(복합 23파트·기본 26파트).
  WO-0004A 골든 **PPTX 16·DOCX 15** + 비정상 9종(`fixtures/GOLDEN_INVENTORY.md`),
  스키마 오라클: [`wo-0004/tools/validate-ooxml.ts`](./wo-0004/tools/validate-ooxml.ts)(전수 71파일),
  [`wo-0003/tools/validate-wo-0003.ts`](./wo-0003/tools/validate-wo-0003.ts),
  [`wo-0002/tools/validate-fixtures.ts`](./wo-0002/tools/validate-fixtures.ts).
- 릴리스 문서: [`../release/`](../release/) — `ENGINE_API`·`CAPABILITY_MATRIX`(77함수, 생성물)·
  `OSS_LICENSE_REPORT`·`RELEASE_MANIFEST`·`ENGINE_CLOSURE_REPORT`.
- 검증: `npm test` **527/527**, `npm run typecheck`, `npm run build`, E2E **108/108**, 패리티 **16/16**,
  보존 35/35, OOXML 48+1, G04 **14/14**(`PASS` — B WO-0004B 수정 후).
  SDK 스키마 오라클 **70/70 valid + 부정 통제 1 invalid** (픽스처 35 + 편집 35 + 부정 1).
  보존 계측 **35/35**(No-op 바이트 100%, 비대상 파트 변경 0).
- 보안: ZIP Bomb 전개 전 차단(ZIP 중앙 디렉터리 사전 검사), XML DOCTYPE/ENTITY·깊이·요소·크기 한도,
  암호화 OOXML 열기 거부, 매크로·전자서명·외부 관계 식별.

## 아직 없는 것 (R1.0 RC 밖 또는 B 소유)

1. **G04 XLSX `changedParts` 결함** — B 수정 대기(`wo-0006/HANDOFF_TO_B.md` §3.1)
2. **G10 Desktop WebView 실행** — B/PO 환경 검증
3. 차트 임베디드 워크북 동기화 — 후속
4. MCP **서버** 구현 — R2.0(비승인 범위). 도구 기술자·호출 경로는 `adapters/mcp`에 완비
5. XLSX 함수 manifest·트랜잭션 — B 소유, R1.0 범위 밖
6. PO 실기기 UAT — 정식 R1.0 릴리스 승인 절차
