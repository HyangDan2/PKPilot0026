# docs/engineering-a — Pickle A 엔지니어링 문서

**소유: Pickle A**

| 워크오더 | 문서 | 상태 |
| --- | --- | --- |
| WO-0000A — Foundation & OSS Selection | [`wo-0000/ENGINEERING_REPORT.md`](./wo-0000/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0000/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0000/HANDOFF_TO_B.md) | **Gate A0 PASS** (계약 v0.2.0) |
| WO-0001A — Common Engine & PPTX PoC | [`wo-0001/ENGINEERING_REPORT.md`](./wo-0001/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0001/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0001/HANDOFF_TO_B.md) | **Gate A1 PASS** (계약 v0.2.1) |
| WO-0002A — DOCX / PPTX Object Control | [`wo-0002/ENGINEERING_REPORT.md`](./wo-0002/ENGINEERING_REPORT.md) · [`QA_REPORT.md`](./wo-0002/QA_REPORT.md) · [`HANDOFF_TO_B.md`](./wo-0002/HANDOFF_TO_B.md) | **Gate A2 PASS** (계약 v0.3.0) |
| WO-0003A~0006A | — | 대기 |

## 현재 상태

- 공용 계약: `@pkpilot0026/contracts` **v0.3.0** — 12개 영역 + `PartStore`·`XlsxEngineSurface`·`OfficeEngine`,
  Stable Object Reference(`pkref1`)·`ObjectSummary.ref`·`ObjectKind` 확장(추가만).
- 공용 커널: `@pkpilot0026/core`의 `DocumentKernel` — 스키마 선검증·낙관적 잠금·실패 롤백(인덱스 재해석 훅)·
  변경 파트·콘텐츠 주소 리비전. PPTX·DOCX가 같은 커널을 쓴다.
- 엔진: `@pkpilot0026/{pptx,docx}` — 슬라이드 추가/복제/삭제/순서, 도형 지오메트리·텍스트·삭제,
  표 셀·행, 발표자 노트, 그림 alt/교체, DOCX 문단·섹션·표·머리글/바닥글·그림.
- 생성 경로: `@pkpilot0026/pptx/create`(`pptxgenjs`), `@pkpilot0026/docx/create`(`docx`, 결정론적 시각 정규화).
- headless: `apps/cli`의 `hd2lab-office` (`catalog`·`inspect`·`slides`·`find`·`replace`·`exec`·`refs`·`resolve`·`create`).
- 픽스처: `fixtures/pptx`(복합 61파트·기본 58파트, **스키마 valid**), `fixtures/docx`(복합 23파트·기본 26파트).
  스키마 오라클: [`wo-0002/tools/validate-fixtures.ts`](./wo-0002/tools/validate-fixtures.ts).
- 검증: `npm test` **298/298**, `npm run typecheck`, `npm run build`, E2E **18/18**.
  SDK 스키마 오라클 **6/6 valid**(픽스처 4 + 편집 산출물 2).

## 아직 없는 것 (다음 워크오더)

1. B Workbench의 새 엔진 표면 UI 배선(슬라이드·도형·표·노트·DOCX 편집) — `apps/workbench`(B 소유)
2. PPTX 마스터/레이아웃/테마 보존 검증, 차트 시리즈 제어, 템플릿 치환 — WO-0003A
3. 트랜잭션·Undo/Redo·Stable Reference 수명주기 — WO-0003A
4. 골든 픽스처 15종·비정상 픽스처, 보안 한도 — WO-0004A
5. Node/Tauri/브라우저 실행 동등성 — WO-0005A
6. `adapters/mcp` — R2.0(비승인 범위)
