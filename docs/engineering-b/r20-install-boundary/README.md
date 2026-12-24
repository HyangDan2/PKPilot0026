# R2.0 P1-1 잔여 교정 — 설치 가능한 제품 경계 (선택 모듈 독립 설치 · 기본 탐색 · 상태 코드)

- 이슈: `HyangDan2/PKPilot0026#86` — 초설이 독립 delta QA / Acting PO [`#issuecomment-8038242056`](https://github.com/HyangDan2/PKPilot0026/issues/86#issuecomment-8038242056) (`P0 0, P1 1 잔여 / Engineering HOLD`)
- 출발점(exact base): **`feat/r20-fix-integration` @ `6d8c37810fc775d4982ae2238a0602b60fe9910a`** (PR `#92` HEAD)
- 브랜치: **`feat/r20-fix-b-install-boundary`** → PR `#92` 를 base 로 하는 Draft PR (PR `#92` 갱신 없음)
- 소유: Pickle B (Integration + Workbench/Desktop)
- 불변: `main@e3992cc` · `beta@0dcfe41` · R1.3 Pages · `.github/workflows` · frozen `MCPilot0001` 정본 · 소비자 레포 · PR `#92`

## 1. 지적 사항과 닫는 방법

> 초설이 delta QA: `mcp_host.rs` 의 `spawn_host` 가 `PKPILOT_MCP_HOST_SCRIPT` 환경변수를 **필수**로 요구하고,
> host CLI 는 별도 frozen platform 경로를 요구한다. `tauri.conf.json` bundle 에는 선택 모듈/launcher packaging 또는
> 기본 탐색 경로가 없고, README 도 소스 checkout 과 환경 설정을 전제한다. 따라서 CI 산출 Office 설치본만으로
> MCP 모듈이 정상 기동된다는 증거가 없다.

최소 범위로 닫는다.

| 지적 | 교정 |
| --- | --- |
| `PKPILOT_MCP_HOST_SCRIPT` 필수 | **개발/테스트용 override** 로만 남기고, 미설정 시 OS 표준 설치 경로를 순서대로 탐색(`apps/desktop/src-tauri/src/mcp_host.rs` · `apps/desktop/host/install-boundary.ts`) |
| 선택 모듈 packaging 없음 | `npm run pack:mcp-module` → **독립 디렉터리 번들** + `manifest.json`(버전·엔트리포인트·파일 sha256·번들 지문·필수 Node 런타임 범위·frozen SDK 호환 범위). `install/verify/uninstall:mcp-module` 제공 |
| host CLI 가 별도 frozen platform 경로 요구 | 런타임 경로는 `MCPILOT_DIR` 또는 설치 시 기록하는 `<module dir>/local.json` 의 `frozenSdkDir`. 없거나 비호환이면 `MCP_SDK_MISSING`/`MCP_SDK_INCOMPATIBLE` 로 **정확히 실패** |
| Office 설치본만으로 기동 증거 없음 | 격리 디렉터리(소스 checkout 외부, 환경 변수 미설정)에 설치 → 기본 탐색 경로로 발견 → **설치된 번들만으로** 기동→등록→연결→정지→재기동→연결→종료 (`tests/core/r20-install-boundary-artifact.test.ts`) |
| README 가 소스 checkout 전제 | 이 문서 + `apps/desktop/README.md` + 루트 `README.md`: **Office 설치본 + 선택 모듈 독립 설치** 절차와 개발용 override 를 분리 기재 |

선택 모듈은 Office 설치본에 **강제 번들되지 않는다**. Office(`HD2Lab Office`)는 MCP 없이 R1.3 과 똑같이 동작하고,
원할 때 선택 모듈을 별도로 설치·제거한다. private SDK(frozen `MCPilot0001`) 원본은 **복사·번들·공개하지 않는다** —
매니페스트에는 호환 범위와 필수 엔트리만 적는다.

## 2. 선택 모듈 독립 설치 · 확인 · 제거

빌드 산출물(개발·배포 준비):

```bash
npm ci
npm run pack:mcp-module
# → dist/mcp-module/hd2lab-office-mcp-module-2.0.0/
#     manifest.json
#     host/office-mcp-host.mjs            (esbuild 번들 — 호스트 sidecar)
#     host/office-mcp-server-child.mjs    (esbuild 번들 — A office-mcp-module + 엔진, 실제 MCP 서버 child)
```

사용자 설치(표준 경로 = `<app_data_dir>/mcp-module`, `app_data_dir` = OS 데이터 디렉터리/`io.hd2lab.office`):

```bash
# --sdk: frozen MCPilot0001 체크아웃 경로(빌드된 dist 포함). 설치 시 local.json 에 기록한다.
npm run install:mcp-module -- --bundle dist/mcp-module/hd2lab-office-mcp-module-2.0.0 --sdk /abs/path/to/MCPilot0001

# 설치 상태 확인(매니페스트·파일 sha256·Node 버전·frozen SDK 호환 범위)
npm run verify:mcp-module

# 제거(선택 모듈 디렉터리만 삭제)
npm run uninstall:mcp-module
```

- 설치 스크립트는 번들의 매니페스트 모양과 파일 해시를 먼저 검증하고, 스테이징 디렉터리에 복사한 뒤 대상
  디렉터리를 통째로 교체한다(부분 설치 없음). `local.json`(기기별 `frozenSdkDir`·설치 시각)은 번들 매니페스트에
  없다 — 같은 번들을 여러 기기에 설치해도 경로가 박히지 않는다.
- 설치는 `--target <module dir>` 로 다른 위치를 지정할 수 있다(표준 탐색 대상은 `<app_data_dir>/mcp-module`).
- `--sdk` 를 주지 않으면 `MCPILOT_DIR` 환경 변수를 기록하고, 그것도 없으면 SDK 경로 없이 설치된 채 경고
  (`MCP_SDK_MISSING`)만 남는다 — 이 상태로 호스트를 켜면 패널에 `MCP_SDK_MISSING` 이 정확히 표시된다.
- 설치 후에는 **환경 변수·소스 checkout 없이** Office 가 표준 경로에서 선택 모듈을 찾아 기동한다.

### 설치 경로(OS별)

| OS | `app_data_dir` (`io.hd2lab.office`) | 기본 탐색 대상 |
| --- | --- | --- |
| Windows | `%APPDATA%\io.hd2lab.office` | `%APPDATA%\io.hd2lab.office\mcp-module` |
| macOS | `~/Library/Application Support/io.hd2lab.office` | `~/Library/Application Support/io.hd2lab.office/mcp-module` |
| Linux | `$XDG_DATA_HOME/io.hd2lab.office` (기본 `~/.local/share/io.hd2lab.office`) | `$XDG_DATA_HOME/io.hd2lab.office/mcp-module` |

Tauri 의 `app.path().app_data_dir()` 와 같은 규칙이다. 그다음 순서로 `<resource_dir>/mcp-module`(설치 관리자가
앱 리소스에 선택 모듈을 함께 넣은 경우)을 본다. `manifest.json` 이 있는 첫 후보를 검사해 그 결과를 그대로
돌려주며, **손상된 사용자 설치를 앱 리소스로 조용히 폴백해 성공하지 않는다**.

## 3. 설치 경계 상태 코드 (구조화 코드 + 한국어 메시지 + `details`)

UI `McpPanel` 은 네이티브 호스트 줄(`mcp-host-status[data-code]`)과 오류 상자(`mcp-host-error[data-code]`,
`mcp-feedback[data-code]`)에 같은 코드를 표시한다. `describeMcpError` 힌트(`MCP_ERROR_HINTS`)도 같은 표다.
거짓 연결·폴백 성공은 없다 — 오류 상태에서 `module.state` 는 `NOT_REGISTERED`, `connection.state` 는 `disconnected` 그대로다.

| 코드 | 의미 | 감지 위치 | `details` 핵심 |
| --- | --- | --- | --- |
| `MCP_MODULE_NOT_INSTALLED` | 표준 탐색 경로에 `manifest.json` 없음 | Rust · Node(`discoverInstalledModule`) | `searchedPaths`, `platform` |
| `MCP_MODULE_MANIFEST_INVALID` | 매니페스트 읽기/JSON/모양(버전·엔트리포인트·해시 필드·안전 경로) 오류 | Rust · Node | `moduleDir`, `reason` |
| `MCP_MODULE_CORRUPT` | 엔트리 누락 · 파일 크기/sha256 불일치 · 번들 지문 불일치 | Rust(실행 전 `node:crypto` 대조) · Node(호스트/검사기) | `moduleDir`, `path`, `reason`, `expectedDigest`/`actualDigest` |
| `MCP_RUNTIME_MISSING` | Node 실행 파일 없음(런타임 의존성 누락) | Rust(`node --version`), 호스트 spawn | `node`, `requiredRange` |
| `MCP_RUNTIME_INCOMPATIBLE` | Node 버전이 `runtime.node` 범위 밖 | Rust · Node | `requiredRange`, `actualVersion` |
| `MCP_SDK_MISSING` | `frozenSdkDir` 미설정/경로 없음/필수 엔트리 누락/버전 읽기 실패 | Rust · Node | `reason`, `sdkDir`, `missing` |
| `MCP_SDK_INCOMPATIBLE` | frozen SDK 버전이 `frozenSdk.compatibleRange` 밖 | Rust · Node | `requiredRange`, `actualVersion`, `sdkDir` |

검증 순서(양쪽 동일): 매니페스트 → 엔트리 존재 → Node 런타임 → 파일 해시 무결성 → frozen SDK(경로·엔트리·버전 범위).
Rust 는 호스트를 **실행하기 전에** 이 검사를 마치고, 호스트 CLI(`office-mcp-host.mjs --module-dir <dir>`)도 시작 시
같은 검사를 다시 한다 — 손상·미설치·SDK 문제면 호스트를 기동하지 않고 모든 RPC 요청에 같은 오류 봉투를
돌려주는 "경계 오류 모드"로 응답한다.

## 4. 매니페스트(`manifest.json`) 필드

```json
{
  "schemaVersion": 1,
  "artifact": "hd2lab-office-mcp-module",
  "version": "2.0.0",
  "module": { "id": "office", "name": "Office Standalone", "version": "2.0.0",
              "toolManifestVersion": "1.0.0", "toolCount": 124,
              "toolListDigest": "3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a" },
  "entryPoint": "host/office-mcp-host.mjs",
  "childEntryPoint": "host/office-mcp-server-child.mjs",
  "files": [{ "path": "host/office-mcp-host.mjs", "sha256": "<64hex>", "bytes": 0 }, …],
  "bundleSha256": "<정렬된 path:sha256 줄들의 sha256>",
  "runtime": { "node": ">=20.19.0" },
  "frozenSdk": { "name": "mcpilot0001", "version": "0.1.0-alpha",
                 "compatibleRange": ">=0.1.0-alpha <0.2.0", "mcpSdkVersion": "1.32.2",
                 "requiredEntries": ["packages/core/dist/index.js", "packages/transports/dist/index.js",
                                     "node_modules/@modelcontextprotocol/sdk/dist/esm/client/index.js", …] },
  "builtAt": "…", "sourceCommit": "…"
}
```

- `files` 는 호스트·자식 번들 2개만 나열한다. frozen SDK(`MCPilot0001`) 원본은 포함하지 않는다.
- `entryPoint`/`childEntryPoint`/`files[].path`/`frozenSdk.requiredEntries` 는 상대 경로만 허용한다
  (절대 경로·`..` 탈출·역슬래시 거부).
- `frozenSdk.compatibleRange` 는 frozen 플랫폼 pin(`MCPilot0001 0.1.0-alpha`, 공식 MCP SDK `1.32.2`)의 호환 범위다.

## 5. 개발/테스트용 override (기본 탐색보다 우선 — 제품 설치 경로 아님)

소스 checkout 에서 TS 원본을 바로 띄울 때만 쓴다. 설치된 제품은 이 변수 없이 기본 탐색으로 동작한다.

| 변수 | 역할 |
| --- | --- |
| `PKPILOT_MCP_HOST_SCRIPT` | 호스트 엔트리 스크립트(예: `apps/desktop/host/office-mcp-host.ts`) — 기본 탐색 대체 |
| `PKPILOT_MCP_HOST_NODE` | Node 실행 파일(기본 `node`) |
| `PKPILOT_MCP_HOST_ARGS` | 추가 인자 JSON 배열 |
| `PKPILOT_MCP_HOST_CWD` | 작업 디렉터리 |
| `MCPILOT_DIR` | frozen `MCPilot0001` 체크아웃(소스/테스트 override · `local.json` 보다 우선) |
| `PKPILOT_MCP_MODULE_DIR` | 호스트 CLI 에 `--module-dir` 로 넘기는 것과 같은 설치 디렉터리(선택) |

## 6. 검증 (BUILT/TESTED vs NOT RUN 정직 분리)

환경: Linux 컨테이너, Node v20.19.5 · frozen `MCPILOT0001` 체크아웃 `/workspace/work/MCPilot0001`, Chromium 1259.
자세한 최종 결과는 PR 본문과 이슈 `#86` 완료 코멘트에 함께 남긴다.

### BUILT / TESTED

| 검사 | 명령 | 결과 |
| --- | --- | --- |
| typecheck 전체 체인(desktop-host 포함) | `npm run typecheck` | PASS |
| production build | `npm run build` | PASS |
| 설치 경계 단위 | `npx vitest run tests/core/r20-install-boundary.test.ts` | 13/13 PASS |
| 설치 아티팩트 통합(실제 pack→설치→기동/연결/정지/재기동, 손상·SDK·미설치) | `MCPILOT_DIR=… npx vitest run tests/core/r20-install-boundary-artifact.test.ts` | 4/4 PASS |
| 컨트롤러 설치 경계 오류 표시 | `npx vitest run apps/workbench/src/lib/__tests__/r20-b-mcp-controller.test.ts` | 15/15 PASS |
| UI E2E(미설치·SDK 비호환 표시, 설치 후 해제) | `npx playwright test tests/e2e/r20-install-boundary-ui.spec.ts --workers=1` | 2/2 PASS |
| P1-1 회귀(실제 host·MCP child E2E) | `tests/e2e/r20-p1-1-native-host.spec.ts` | 2/2 PASS |
| R2.0 B 회귀 E2E | `tests/e2e/r20-agent-integration-b.spec.ts` | 9/9 PASS |
| P1-1 브리지·호스트 코어 통합 | `r20-p1-1-native-bridge.test.ts` 10/10 · `tests/core/r20-p1-1-native-host.test.ts` 4/4 | PASS |
| GitHub Actions CI(push 후) | Windows/macOS `tauri build` 로 `mcp_host.rs` 컴파일 포함 7/7 | PR/이슈 코멘트에 run ID·SHA 기재 |

### NOT RUN

- **실제 native GUI 실행(Windows NSIS/MSI · macOS app/dmg 설치본에서 Tauri IPC 경로로 설치 경계 검증)**: NOT RUN —
  이 컨테이너에 Rust 툴체인·macOS/Windows 실기·WebKitGTK 가 없다. CI 의 `tauri build` 가 `mcp_host.rs` 컴파일과
  패키징을 실검증하지만, 설치본을 실행하는 native GUI smoke 는 실기(Owner UAT) 몫이다.
- **Tauri `app.path().app_data_dir()`/`resource_dir()` 실제 반환값 확인**: NOT RUN(실기 필요). 규칙은 Tauri 문서와
  같은 `데이터 디렉터리/io.hd2lab.office` 이며, Node 쪽(`resolveAppDataDir`)과 같은 표를 쓴다.
- **실제 소비자 레포(`HDAI/HD2AI`, `CHAI/CH2AI`) 실연결 · 실모델(LLM) E2E · 실제 키/운영 데이터**: NOT RUN(불변).
- **frozen `MCPilot0001` 수정**: 없음(읽기 전용 사용).
