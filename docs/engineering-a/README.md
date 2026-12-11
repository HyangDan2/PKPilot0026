# docs/engineering-a — Pickle A 엔지니어링 문서

**소유: Pickle A**

| 워크오더 | 문서 | 상태 |
| --- | --- | --- |
| WO-0000A — Foundation & OSS Selection | [`wo-0000/ENGINEERING_REPORT.md`](./wo-0000/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0000/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0000/HANDOFF_TO_B.md) | **Gate A0 PASS** (계약 v0.2.0) |
| WO-0001A — Common Engine & PPTX PoC | [`wo-0001/ENGINEERING_REPORT.md`](./wo-0001/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0001/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0001/HANDOFF_TO_B.md) | **Gate A1 PASS** (계약 v0.2.1 · B UI 배선 이관) |
| WO-0002A~0006A | — | 대기 |

## 현재 상태

- 공용 계약: `@pkpilot0026/contracts` **v0.2.1** (12개 영역 + `PartStore`·`XlsxEngineSurface`·`OfficeEngine`, 0.2.0 대비 추가만)
- 공용 커널: `@pkpilot0026/core`의 `DocumentKernel` — 스키마 선검증·낙관적 잠금·실패 롤백·변경 파트·콘텐츠 주소 리비전
- 엔진: `@pkpilot0026/opc` → `@pkpilot0026/{pptx,docx}`. PPTX는 슬라이드·도형 인벤토리와 텍스트 찾기/치환까지
- 생성 경로: `@pkpilot0026/pptx/create`(`pptxgenjs`), `@pkpilot0026/docx/create`(`docx`) — 편집 번들과 분리
- headless: `apps/cli`의 `hd2lab-office` (`catalog`·`inspect`·`slides`·`find`·`replace`·`create`)
- 픽스처: `fixtures/pptx`(복합 61파트·기본 58파트), `fixtures/docx`(복합 23파트·기본 26파트)
- 검증: `npm test` **148/148**, `npm run typecheck`, `npm run build`, E2E 6/6 통과. 브라우저 4런타임 증거는
  [`wo-0001/tools/browser-gate-a1.mjs`](./wo-0001/tools/browser-gate-a1.mjs).

## 아직 없는 것 (다음 워크오더)

1. B Workbench의 PPTX 화면 배선 — `apps/workbench`(B 소유)
2. `adapters/mcp` — R2.0(비승인 범위)
3. 객체 삭제·이동, 슬라이드 추가/삭제/복제, 스타일·이미지·차트 편집 — WO-0002A/0003A
4. 트랜잭션·Undo/Redo — WO-0003A
