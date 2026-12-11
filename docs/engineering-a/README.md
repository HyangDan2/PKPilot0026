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
| WO-0006A — Engine Closure & Release Handoff | — | 다음 |

## 현재 상태

- 공용 계약: `@pkpilot0026/contracts` **v0.5.0** — 12개 영역 + `PartStore`·`XlsxEngineSurface`·`OfficeEngine`,
  Stable Object Reference 수명주기, `CommandResult`, Transaction/History/Batch, `RuntimeAdapter`·
  Headless 보고·패리티 관측·함수 manifest 타입(전부 추가).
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
- 검증: `npm test` **455/455**, `npm run typecheck`, `npm run build`, E2E **32/32**, 패리티 **16/16**.
  SDK 스키마 오라클 **70/70 valid + 부정 통제 1 invalid** (픽스처 35 + 편집 35 + 부정 1).
  보존 계측 **35/35**(No-op 바이트 100%, 비대상 파트 변경 0).
- 보안: ZIP Bomb 전개 전 차단(ZIP 중앙 디렉터리 사전 검사), XML DOCTYPE/ENTITY·깊이·요소·크기 한도,
  암호화 OOXML 열기 거부, 매크로·전자서명·외부 관계 식별.

## 아직 없는 것 (다음 워크오더)

1. B Workbench의 새 함수 UI 배선(차트·레이아웃·템플릿·트랜잭션/배치) — `apps/workbench`(B 소유)
2. 차트 임베디드 워크북 동기화 — 후속
3. Tauri WebView 실행 패리티 — 절차·번들 인계 완료, 실행은 B/PO 환경(UNVERIFIED)
4. MCP **서버** 구현 — R2.0(비승인 범위). 도구 기술자·호출 경로는 `adapters/mcp`에 완비
5. XLSX 어댑터·manifest — B 소유, WO-0006A G04
