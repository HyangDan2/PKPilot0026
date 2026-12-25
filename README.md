# PKPilot0026 — Office Standalone R1.0

HD2Lab Office Standalone: 브라우저·데스크톱(Tauri)에서 동작하는 오피스 문서(XLSX·PPTX·DOCX) 워크벤치.

- 제품 트랙: **Office Standalone R1.0**
- 저장소 역할: 모노레포 (npm workspaces)
- 기본 브랜치: `main` (PO 승인 전까지 `beta`만 사용)
- 현재 기준선: `WO-0005B — Tauri Desktop Standalone` (`beta` `dc4533e` = WO-0006A 계약 v1.0.0·G04 PASS `29541ed` 위) + Muse QA 후속 수정 QF-001(`4365884` — 파일 선택 취소 판정)·QF-003(`3ce60e9` — 이 문서), 문서 `a84bf2c`
- 이전 기준선: `WO-0004B — Reliability, Fidelity & Performance` (`103a2d9`) · `WO-0003B — Advanced Workbench`
- 이전 기준선: `WO-0002B — Object Control & Inspector` · `WO-0001B — XLSX Engine & Static Workbench` · `WO-0000B — Repository Bootstrap & Product Foundation`

## 구성

| 경로 | 소유 | 내용 |
| --- | --- | --- |
| `packages/contracts` | Pickle A | 문서 모델 계약(placeholder) |
| `packages/core` | Pickle A | 공용 코어 파이프라인(placeholder) |
| `packages/opc` | Pickle A | OPC(ZIP/관계) 계층(placeholder) |
| `packages/pptx` | Pickle A | PPTX 리더/라이터(placeholder) |
| `packages/docx` | Pickle A | DOCX 리더/라이터(placeholder) |
| `packages/xlsx` | Pickle B | XLSX 리더/라이터 · **브라우저 엔진**(`src/browser`) · **범위/서식/병합**(`range.ts`·`styles-patch.ts`) · **패키지 증분 저장**(`package.ts`) · **계약 세션**(`src/session.ts`) · ExcelJS(Node) 드라이버 |
| `apps/workbench` | Pickle B | React + Vite 정적 워크벤치 — XLSX 실동작, A 계약 함수 74개(PPTX 40·DOCX 34) 실행, 공통 탐색기·검사기·명령 패널 |
| `apps/desktop` | Pickle B | Tauri v2 데스크톱 셸(웹과 같은 번들, 네이티브 대화상자·FS 플러그인) |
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
npm run qa:desktop-parity # 웹 ↔ 데스크톱 파일 접근/exportDigest 패리티
npm run tauri --workspace @pkpilot0026/desktop -- build  # Tauri v2 데스크톱 패키징(.msi/.exe · .dmg/.app)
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

## WO-0002B 객체 제어 · 공통 검사기

```ts
import { openWorkbookPackage, withBaseFingerprints, addSheetToPackage, exportWorkbookPackage } from '@pkpilot0026/xlsx';

const opened = await openWorkbook(bytes, 'sales.xlsx');
const pkg = withBaseFingerprints(openWorkbookPackage(bytes, 'sales.xlsx'), opened.workbook);
const added = addSheetToPackage(pkg, '신규');            // 실제 시트 파트 + 관계
const report = await exportWorkbookPackage(added.pkg, model);
// report.preservedSheetParts: 원본 바이트 그대로 쓴 시트
// report.rewrittenParts: 내용이 바뀌어 다시 쓴 시트
// report.verified: 형식 검증 + 재개방 모델 비교 + 보존 파트 바이트 재확인
```

- **범위**: `A1:C3` 읽기/쓰기/지우기, 서식 패치(굵게·색·채움·표시 형식·정렬), 병합/해제.
- **시트**: 추가·삭제·복제·이름 변경이 `workbook.xml`·관계·ContentTypes·app.xml까지 갱신되고,
  손대지 않은 시트 파트는 **바이트 그대로** 보존된다.
- **서식**: 기존 `styles.xml`에 새 xf만 덧붙여 다른 시트의 `s="N"` 인덱스를 깨지 않는다.
- **수식 계약**: 9개 함수 부분집합만 계산하고, 미지원 수식은 **기존 캐시 값을 보존**한다
  (결과를 만들어 내지 않는다). 저장 시 `fullCalcOnLoad`로 Excel 재계산을 유도한다.
- **공통 UI**: 탐색기(Workbook/Slide/Document 계층), 검사기(속성 + 실제 Capability),
  명령 패널(형식별 명령 + 미지원 이유 표시).
- **Undo/Redo**: 계약 `Transaction`(WO-0003A A306) 대기 — 툴바에 비활성 상태로 표시한다.

## WO-0004B 신뢰성·원본보존·성능 (Gate B4)

```bash
npm run fixtures:xlsx        # XLSX Golden 18종 + 경계 13종 재생성(결정적)
npm run qa:preservation:b    # 18종 보존 계측 — 비대상 파트 변경 0 · 유실 0
npm run qa:ooxml:b           # 원본 18 + 편집 18 = 36파일 Open XML SDK 검증
npm run qa:perf:b            # Import·Discovery·Command·Export·Reopen 실측
```

- **XLSX 방어선(B410)**: ZIP 중앙 디렉터리를 전개 전에 검사해 ZIP64·중복 엔트리·경로 탈출·
  압축 폭탄(비율 200x)·암호화 엔트리를 거부한다. OPC 게이트는 관계 대상 존재·중복 rId·
  DOCTYPE/ENTITY·암호화 파트를 `INVALID_PACKAGE`/`UNSUPPORTED_FEATURE`로 막는다.
- **원본 보존(B408)**: Golden 18종 203개 파트에서 무편집 바이트 동일 203/203, 셀 편집 후
  비대상 파트 변경 0·유실 0·재개방 차이 0. 모델 밖 서식(테두리)은 원본 `s`를 다시 써서 유지한다.
- **Web Worker(B405)**: 48KiB 초과 XLSX 열기와 400행 초과 내보내기를 워커에서 실행.
  2,000행 XLSX에서 유휴 프레임 최대 공백이 100ms → **16.7ms**로 줄고, 재열기는 97ms다.
- **모바일(B407)**: 1440×900·390×844 × 라이트/다크에서 가로 넘침 0px(이전 69px 수정).
- **외부 전송 0(B409)**: Playwright 라우트 모니터로 3형식 열기·편집·미리보기·저장에서 외부 요청 0건.

자세한 설계·검증·인수인계는 [`docs/engineering-b/wo-0004/`](docs/engineering-b/wo-0004/)에 있다.

## WO-0005B 데스크톱 (Gate B5)

```bash
npm run qa:desktop-parity   # 웹(Chromium) ↔ 데스크톱(Node 실제 FS) exportDigest·저장 바이트 비교
npm run tauri --workspace @pkpilot0026/desktop -- build   # .msi/.exe(Windows) · .dmg/.app(macOS)
```

- `apps/desktop`는 **웹과 같은 React UI·같은 TS 엔진**을 Tauri v2 WebView에 올린다. Rust에는 Office 로직이 없다.
- 파일 접근은 `apps/workbench/src/lib/platform/file-access.ts`의 어댑터 하나로 갈린다:
  웹 = 숨은 input + 다운로드 / 데스크톱 = 네이티브 대화상자 + FS 플러그인(`fs:allow-read/write-file`,
  스코프 `$DOCUMENT·$DESKTOP·$DOWNLOAD` + 대화상자가 실행 중 허용한 경로).
- 오프라인: 외부 요청·로컬 HTTP 서버 없음(`tauri://`, CSP `default-src 'self'`).
- CI `.github/workflows/desktop.yml`이 windows-latest·macos-latest에서 실제 패키징을 빌드하고
  아티팩트 크기·sha256을 실측한다.
- GUI 실제 기동·기동시간·RAM은 **NOT RUN**(실기기 필요) — `docs/engineering-b/wo-0005/` 참조.

## 선택 모듈 — Office MCP Module 독립 배포 (R2.0 P1-1)

Office 설치본은 MCP 없이 그대로 동작하고, MCP 연동은 **선택 모듈**을 별도로 설치할 때만 켜진다.

### 최종 사용자 — 배포 아카이브 + Node.js `>=20.19.0` 만 필요 (repo checkout·tsx·npm 불필요)

```bash
tar -xzf hd2lab-office-mcp-module-2.0.0.tar.gz
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs install --sdk /path/to/frozen/MCPilot0001
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs verify
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs uninstall
```

- 배포 아티팩트: `hd2lab-office-mcp-module-2.0.0.tar.gz` + `.sha256`(체크섬 확인 후 사용), 별도 증적 브랜치에 커밋(이슈 `#86` 코멘트에 URL·sha256).
- `frozen MCPilot0001 SDK` 는 승인된 **별도 런타임 의존성** — 번들·아카이브에 포함하지 않고 설치 시 경로만 기록한다.
- 설치/제거 대상은 소유권을 검증한다: 비어 있지 않은 비모듈 폴더·파일·심볼릭·루트·홈은 `MCP_TARGET_*` 코드로 거부하고, 소유 모듈 폴더의 무관 파일은 업데이트·제거 시에도 보존하며, 실패 시 rollback 한다. 소유 설치본 내부의 관리 경로 구성요소(상위 디렉터리 포함)가 심볼릭 링크이거나 `realpath` 가 모듈 경계 밖이면 변경 전에 거부하고, rollback 실패 시에는 백업 디렉터리를 보존한 채 non-zero 로 실패한다.

### 개발자 — 번들·아카이브 재생성

```bash
npm run pack:mcp-module        # 독립 번들(host 2개 + cli/office-mcp-module.mjs + manifest.json) + tar.gz + .sha256 → dist/mcp-module/
npm run install:mcp-module -- --bundle dist/mcp-module/hd2lab-office-mcp-module-2.0.0 --sdk /path/to/frozen/MCPilot0001   # 개발 편의
npm run verify:mcp-module      # 설치 검사(매니페스트·sha256·Node 버전·frozen SDK)
npm run uninstall:mcp-module   # 설치 디렉터리 제거
```

- 설치 위치는 OS 표준 사용자 앱 데이터 경로 `<app_data_dir>/mcp-module`(Windows `%APPDATA%\io.hd2lab.office\mcp-module`,
  macOS `~/Library/Application Support/io.hd2lab.office/mcp-module`, Linux `$XDG_DATA_HOME/io.hd2lab.office/mcp-module`)이고,
  데스크톱은 환경 변수 없이 이 경로를 기본 탐색한다(그다음 `<resource_dir>/mcp-module`).
- 미설치·손상·Node 런타임 누락·frozen SDK 누락/비호환은 구조화 코드(`MCP_MODULE_NOT_INSTALLED` 등)와 한국어 안내로
  Workbench `MCP 연동…` 패널에 정확히 표시된다. `PKPILOT_MCP_HOST_SCRIPT`·`MCPILOT_DIR` 는 개발/테스트용 override다.
- frozen `MCPilot0001` SDK(private) 원본은 복사하지 않는다 — 설치는 `--sdk` 경로를 `<module dir>/local.json` 에 기록한다.
- 상세 절차·상태 코드·검증: [`docs/engineering-b/r20-install-boundary/`](docs/engineering-b/r20-install-boundary/README.md)

## WO-0003B 고급 워크벤치 (Gate B3)

```bash
npm run poc:xlsx:advanced   # 고급/대형 골든 픽스처 재생성
npm run qa:ooxml            # Open XML SDK 스키마 오라클(긍정 12 · 부정 1)
```

- **XLSX 보존(B302·B303)**: 내용이 바뀐 시트는 모델 전체 재작성이 아니라 **원본 시트 XML 패치**다.
  조건부 서식·데이터 유효성·`extLst`·`drawing`·`oleObjects`·`controls`·`tableParts`·자동 필터·
  인쇄 설정·행 높이·열 서식이 원본 그대로 남고, 저장 후 기능 수와 관계 대상 파트 존재까지 검증한다.
- **XLSX 객체(B301)**: `inspectXlsxObjects`로 표·차트·그림·OLE·컨트롤을 해석하고, 표 속성과 차트
  제목만 제한 편집한다(그 밖은 보존 + 명시적 미지원).
- **프리뷰(B305·B307)**: PPTX는 `p:sldSz` 비율로 도형·표를 배치하고 그림/차트는 "미리보기 미지원"
  상자로 표시한다. DOCX는 문단·표를 페이지로 조판하고 그림·각주를 하단에 명시한다.
- **고밀도 그리드(B306)**: 240행 초과 시 보이는 구간만 렌더(가상화), 밀도 토글.
- **배치(B311)**: 명령 패널의 배치 탭. XLSX는 스냅샷 롤백, PPTX·DOCX는 엔진 `*.batch.execute`.
- **Undo/Redo·Transaction(B312)**: PPTX·DOCX는 A306 `history.*`/`transaction.*`에 연결,
  XLSX는 워크벤치 스냅샷 히스토리(깊이 100).
- **레이아웃**: 탐색기·검사기 리사이즈 핸들, 860px 이하 드로어 전환.

자세한 설계·검증·인수인계는 [`docs/engineering-b/wo-0003/`](docs/engineering-b/wo-0003/)에 있다.

## PPTX · DOCX (Pickle A 엔진 — 계약 함수 74개)

워크벤치는 `@pkpilot0026/pptx`·`@pkpilot0026/docx`를 **지연 로딩**으로 불러 `.pptx`/`.docx`를 열고,
A의 계약 함수를 실행한다. 엔진 인벤토리는 **PPTX 40 · DOCX 34**(계약 v1.0.0, `CAPABILITY_MATRIX.md`와 동일)이며,
화면은 **큐레이션된 패널 명령**(객체 도구·`commands.ts`의 자주 쓰는 명령)과 **계약 함수 직접 실행**
(`functionId` + JSON 요청, 74개 전부) 두 갈래로 나뉜다.

- PPTX: 슬라이드 추가/복제/삭제/이동, 도형 위치·크기(EMU)·텍스트·삭제, 표 셀·행, 발표자 노트,
  그림 대체 텍스트·교체(같은 포맷).
- DOCX: 문단 목록/삽입/삭제/교체, 섹션 페이지 설정, 표 셀·행, 머리글/바닥글 텍스트, 그림 조회·교체.
- 탐색기·검사기는 `pkref1:` 안정 객체 참조를 표시하고, 편집 요청에 `{ ref }`로 넘긴다.
- 변경이 없으면 저장은 **입력 바이트 그대로**이며, 생성(`/create`)은 별도 청크로 분리된다.

R1.0 계약 v1.0.0의 함수 인벤토리 **총계는 77개**(PPTX 40 · DOCX 34 · XLSX 3)이며, 이는
`docs/release/CAPABILITY_MATRIX.md`·`docs/release/RELEASE_MANIFEST.json`과 같은 수치다. XLSX 3개
(`xlsx.sheet.list`·`xlsx.sheet.read`·`xlsx.cell.set`)는 B의 XLSX 엔진 `ContractSession`이 실행하고
(`packages/xlsx/src/session.ts`), 워크벤치의 XLSX 화면은 같은 엔진의 브라우저 API를 직접 쓴다.

## 라이선스

저장소 코드는 사내 프로젝트 자산입니다. 사용 OSS 후보의 라이선스는
[`docs/engineering-b/wo-0000/ENGINEERING_REPORT.md`](docs/engineering-b/wo-0000/ENGINEERING_REPORT.md)에 정리되어 있습니다.
