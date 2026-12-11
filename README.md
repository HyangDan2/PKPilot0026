# PKPilot0026 — Office Standalone R1.0

HD2Lab Office Standalone: 브라우저·데스크톱(Tauri)에서 동작하는 오피스 문서(XLSX·PPTX·DOCX) 워크벤치.

- 제품 트랙: **Office Standalone R1.0**
- 저장소 역할: 모노레포 (npm workspaces)
- 기본 브랜치: `main` (PO 승인 전까지 `beta`만 사용)
- 현재 기준선: `WO-0001B — XLSX Engine & Static Workbench` (`beta`, WO-0000A Gate A0 위)
- 이전 기준선: `WO-0000B — Repository Bootstrap & Product Foundation`

## 구성

| 경로 | 소유 | 내용 |
| --- | --- | --- |
| `packages/contracts` | Pickle A | 문서 모델 계약(placeholder) |
| `packages/core` | Pickle A | 공용 코어 파이프라인(placeholder) |
| `packages/opc` | Pickle A | OPC(ZIP/관계) 계층(placeholder) |
| `packages/pptx` | Pickle A | PPTX 리더/라이터(placeholder) |
| `packages/docx` | Pickle A | DOCX 리더/라이터(placeholder) |
| `packages/xlsx` | Pickle B | XLSX 리더/라이터 · **브라우저 엔진**(`src/browser`) · **계약 세션**(`src/session.ts`) · ExcelJS(Node) 드라이버 |
| `apps/workbench` | Pickle B | React + Vite 정적 워크벤치 — XLSX 실동작 + PPTX/DOCX 인벤토리·런 편집 |
| `apps/desktop` | Pickle B | Tauri v2 준비 스캐폴드 |
| `apps/cli` | Pickle A | CLI 스캐폴드 |
| `adapters/mcp` | Pickle A | MCP 어댑터 스캐폴드 |
| `tests/core` | 공용 | Vitest 단위 테스트 |
| `tests/e2e` | 공용 | Playwright 브라우저 스모크 |
| `docs/engineering-a` | Pickle A | 엔지니어링 문서 |
| `docs/engineering-b/wo-0000` | Pickle B | WO-0000 검증·QA·인수인계 문서 |
| `.github/workflows` | 공용 | CI(typecheck · test · build) + Pages 배포 |

## 요구 환경

- Node.js **20 이상**(LTS) — 개발·CI 기준 `20.x`
- npm **10 이상** (`package-lock.json` 사용)
- TypeScript **5.6+**, `strict`, ESM

## 시작하기

```bash
npm ci
npm run typecheck   # tsc -b (workspace 전체)
npm test            # Vitest (packages + tests/core)
npm run build       # apps/workbench Vite production build
npm run test:e2e    # Playwright 스모크 + XLSX 실동작 E2E (build 결과물 대상)
npm run poc:xlsx:browser  # 브라우저 엔진으로 fixtures/xlsx/browser-workbook.xlsx 재생성
npm run qa:ooxml          # Open XML SDK 스키마 오라클(긍정 3 · 부정 통제 1)
```

## 브라우저 XLSX 엔진 (WO-0001B)

`packages/xlsx/src/browser`는 **브라우저에서 실제 `.xlsx`를 만들고 여는** 순수 TypeScript
구현이다(DOM·Node `fs` 비의존, `Uint8Array` 입출력). ExcelJS는 Node 전용 드라이버로 남아
있고, 워크벤치는 브라우저 엔진만 쓴다.

```ts
import { openWorkbook, exportWorkbook } from '@pkpilot0026/xlsx';

const opened = await openWorkbook(bytes, 'sales.xlsx');   // 실제 파일 → 모델
const report = await exportWorkbook(opened.workbook);     // 쓰기 → 형식 검증 → 재개방 비교
// report.bytes, report.verified, report.diffs, report.parts
```

- ZIP/OPC: `fflate` 0.8.4 (MIT) · XML: `fast-xml-parser` 5.12.1 (MIT)
- 수식·표시 형식·글꼴/채움·병합·틀 고정·열 너비·탭 색 보존, 형식 탐지는 확장자 + ZIP/OPC 구조 이중 검증
- 외부 전송 없음(네트워크 API 미사용, `tests/core/offline.test.ts`가 강제)
- 계약 v0.2.0 정렬: `@pkpilot0026/xlsx/session`의 `XlsxDocument`가 `DocumentSession` + `XlsxEngineSurface`를
  구현하고 Pickle A의 `PackagePartStore`·`ExecutionResult`·`documentId`/리비전 규약을 그대로 쓴다

## PPTX · DOCX (Pickle A 엔진 배선)

워크벤치는 `@pkpilot0026/pptx`·`@pkpilot0026/docx`를 **지연 로딩**으로 불러 `.pptx`/`.docx`를 열고
슬라이드·구역 인벤토리와 텍스트 런을 편집한다. 변경이 없으면 저장은 **입력 바이트 그대로**이며,
생성(`/create`, pptxgenjs·docx)은 별도 청크로 분리되어 초기 번들에 들어가지 않는다.
현재 버전의 편집 범위는 A 엔진이 지원하는 **텍스트 런 치환**이다(차트·이미지·슬라이드 삭제는 미지원).

## 라이선스

저장소 코드는 사내 프로젝트 자산입니다. 사용 OSS 후보의 라이선스는
[`docs/engineering-b/wo-0000/ENGINEERING_REPORT.md`](docs/engineering-b/wo-0000/ENGINEERING_REPORT.md)에 정리되어 있습니다.
