# docs/engineering-a — Pickle A 엔지니어링 문서

**소유: Pickle A**

| 워크오더 | 문서 | 상태 |
| --- | --- | --- |
| WO-0000A — Foundation & OSS Selection | [`wo-0000/ENGINEERING_REPORT.md`](./wo-0000/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0000/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0000/HANDOFF_TO_B.md) | **Gate A0 PASS** (계약 v0.2.0) |
| WO-0001A — Common Engine & PPTX PoC | — | 대기 |
| WO-0002A~0006A | — | 대기 |

## 현재 상태

- 공용 계약: `@pkpilot0026/contracts` **v0.2.0** (12개 영역 + `PartStore`·`XlsxEngineSurface`·`OfficeEngine`)
- 엔진: `@pkpilot0026/opc` → `@pkpilot0026/{pptx,docx}` (열기·조회·텍스트 런 편집·보존 내보내기)
- 생성 경로: `@pkpilot0026/pptx/create`(`pptxgenjs`), `@pkpilot0026/docx/create`(`docx`) — 편집 번들과 분리
- 픽스처: `fixtures/pptx`(복합 61파트·기본 58파트), `fixtures/docx`(복합 23파트·기본 26파트)
- 검증: `npm test` 80/80, `npm run typecheck`, `npm run build` 통과. 교차 런타임은
  [`wo-0000/tools/cross-runtime.mjs`](./wo-0000/tools/cross-runtime.mjs)로 재현.

## 아직 없는 것 (다음 워크오더)

1. `apps/cli`(Node CLI) — WO-0005A A501~A506 범위
2. `adapters/mcp` — R2.0(비승인 범위)
3. 객체 삭제·이동, 슬라이드 조작, 스타일·이미지·차트 편집 — WO-0002A/0003A
4. 트랜잭션·Undo/Redo — WO-0003A
