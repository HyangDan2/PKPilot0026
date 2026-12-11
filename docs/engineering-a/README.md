# docs/engineering-a — Pickle A 엔지니어링 문서

**소유: Pickle A**

| 워크오더 | 문서 | 상태 |
| --- | --- | --- |
| WO-0000A — Foundation & OSS Selection | [`wo-0000/ENGINEERING_REPORT.md`](./wo-0000/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0000/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0000/HANDOFF_TO_B.md) | **Gate A0 PASS** (계약 v0.2.0) |
| WO-0001A — Common Engine & PPTX PoC | [`wo-0001/ENGINEERING_REPORT.md`](./wo-0001/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0001/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0001/HANDOFF_TO_B.md) | **Gate A1 PASS** (계약 v0.2.1) |
| WO-0002A — DOCX / PPTX Object Control | [`wo-0002/ENGINEERING_REPORT.md`](./wo-0002/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0002/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0002/HANDOFF_TO_B.md) | **Gate A2 PASS** (계약 v0.3.0) |
| WO-0003A — Advanced Object Control & Transaction | [`wo-0003/ENGINEERING_REPORT.md`](./wo-0003/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0003/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0003/HANDOFF_TO_B.md) | **Gate A3 PASS** (계약 v0.4.0) |
| WO-0004A~0006A | — | 대기 |

## 현재 상태

- 공용 계약: `@pkpilot0026/contracts` **v0.4.0** — 12개 영역 + `PartStore`·`XlsxEngineSurface`·`OfficeEngine`,
  Stable Object Reference 수명주기, `CommandResult`, Transaction/History/Batch 타입(전부 추가).
- 공용 커널: `@pkpilot0026/core`의 `DocumentKernel` — 스키마 선검증·낙관적 잠금·실패 롤백·변경 파트·
  콘텐츠 주소 리비전 + Undo/Redo 스택·트랜잭션 관리자·배치 실행·참조 장부. PPTX·DOCX가 같은 커널을 쓴다.
- 엔진: `@pkpilot0026/{pptx,docx}` — 슬라이드·도형·표·노트·그림에 더해 레이아웃 placeholder, 차트 시리즈/제목,
  DOCX 머리글/바닥글 생성·다단·페이지 번호, 템플릿 치환, 배치·트랜잭션·참조 수명주기.
- 생성 경로: `@pkpilot0026/pptx/create`(`pptxgenjs`), `@pkpilot0026/docx/create`(`docx`, 결정론적 시각 정규화).
- headless: `apps/cli`의 `hd2lab-office` (`catalog`·`inspect`·`slides`·`find`·`replace`·`exec`·`refs`·`resolve`·
  `check`·`capability`·`layout`·`chart`·`template`·`batch`·`tx`·`create`).
- 픽스처: `fixtures/pptx`(복합 61파트·기본 58파트, **스키마 valid**), `fixtures/docx`(복합 23파트·기본 26파트).
  스키마 오라클: [`wo-0003/tools/validate-wo-0003.ts`](./wo-0003/tools/validate-wo-0003.ts),
  [`wo-0002/tools/validate-fixtures.ts`](./wo-0002/tools/validate-fixtures.ts).
- 검증: `npm test` **351/351**, `npm run typecheck`, `npm run build`, E2E **18/18**.
  SDK 스키마 오라클 **6/6 valid**(픽스처 4 + WO-0003A 편집 산출물 2).

## 아직 없는 것 (다음 워크오더)

1. B Workbench의 새 함수 UI 배선(차트·레이아웃·템플릿·트랜잭션/배치) — `apps/workbench`(B 소유)
2. 차트 임베디드 워크북 동기화, 보존 지표 하네스 — WO-0004A
3. 골든 픽스처 15종·비정상 픽스처, 보안 한도 — WO-0004A
4. Node/Tauri/브라우저 실행 동등성 — WO-0005A
5. `adapters/mcp` — R2.0(비승인 범위)
