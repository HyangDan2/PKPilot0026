# R2.0 P1-1 잔여 교정 — 설치 가능한 제품 경계 (선택 모듈 독립 배포 아티팩트 · 기본 탐색 · 상태 코드)

- 이슈: `HyangDan2/PKPilot0026#86` — 초설이 독립 delta QA / Acting PO [`#issuecomment-8038242056`](https://github.com/HyangDan2/PKPilot0026/issues/86#issuecomment-8038242056) → [`#issuecomment-8049794871`](https://github.com/HyangDan2/PKPilot0026/issues/86#issuecomment-8049794871) → [`#issuecomment-8057421726`](https://github.com/HyangDan2/PKPilot0026/issues/86#issuecomment-8057421726) → **최종 잔여 지적 [`#issuecomment-8064955800`](https://github.com/HyangDan2/PKPilot0026/issues/86#issuecomment-8064955800)**
- 출발점(exact base): **`feat/r20-fix-integration` @ `6d8c37810fc775d4982ae2238a0602b60fe9910a`** (PR `#92` HEAD) → `feat/r20-fix-b-install-boundary` @ **`d5001fd361005936ffa41ac866b3c4b25c48375c`** (PR `#94` HEAD) → `feat/r20-fix-b-dist-artifact` @ **`433a96cdd35adbf16d570ac53ffaefb52bb1e086`** (PR `#96` HEAD) → `feat/r20-fix-b-safe-target` @ **`06dc5bcc357a5f190ec7878791bd96e8a1a2852e`** (PR `#97` HEAD)
- 브랜치: **`feat/r20-fix-b-symlink-boundary`** → PR `#97` 을 base 로 하는 Draft PR (PR `#92`·`#94`·`#96`·`#97` 갱신 없음)
- 소유: Pickle B (Integration + Workbench/Desktop)
- 불변: `main@e3992cc` · `beta@0dcfe41` · R1.3 Pages · `.github/workflows` · frozen `MCPilot0001` 정본 · 소비자 레포 · PR `#92`/`#94`/`#96`

> **최종 잔여 교정(`feat/r20-fix-b-symlink-boundary`) — 관리 경로 하위 심볼릭 링크 · realpath 경계 검증**
> 초설이 delta QA `#issuecomment-8064955800`: 소유 매니페스트가 있는 설치본 내부에서 관리 파일의 상위 디렉터리가
> 심볼릭 링크면 `removeManagedFiles` 가 leaf `lstat`·`unlink` 만 해 링크 너머 외부의 같은 이름 파일을 삭제했다.
> 이제 소유 확인된 설치본의 **모든 관리 경로 구성요소(상위 디렉터리 포함)**를 `lstat` 으로 검사해 심볼릭 링크가 있거나
> `realpath` 가 모듈 경계(`targetDir` 실제 경로) 밖이면 **변경 전에** `MCP_TARGET_PATH_UNSAFE` 로 거부한다.
> 롤백 복원에 실패하면 성공을 주장하지 않고 non-zero 실패로 보고하며 유일한 백업 디렉터리를 보존한다.
> 정상 설치/업데이트/검증/제거 흐름과 기존 오류 코드 7종, 무관 파일 보존은 그대로다.
>
> 이전 교정(`feat/r20-fix-b-safe-target`) — 초설이 delta QA `#issuecomment-8057421726` 후속: 대상 경로 **소유권 검증**
> (비모듈 폴더·경로 오지정 거부, 무관 파일 보존, 업데이트 실패 rollback).

## 1. 지적 사항과 닫는 방법

> 초설이 delta QA (`#issuecomment-8049794871`): `pack:mcp-module` 산출물은 host/child 2개 + `manifest.json` 뿐이고
> 설치/검증/제거 명령 자체가 repo 의 `tsx`/`npm` 스크립트에 의존한다. 문서도 사용자를 개발 checkout 의 `npm run` 방식으로
> 안내하며, 독립 배포 가능한 모듈 설치 아티팩트가 없다.

이번 교정은 **독립 배포 아티팩트**로 이 경계를 닫는다. 이미 검증한 pack/host/탐색/오류 코드 7종은 재설계하지 않는다.

| 지적 | 교정 |
| --- | --- |
| 설치/검증/제거가 repo `tsx`/`npm` 스크립트 의존 | `install`/`verify`/`uninstall` 로직을 **esbuild standalone ESM CLI** `cli/office-mcp-module.mjs` 로 번들해 `pack:mcp-module` 산출물에 포함. `manifest.files[]`·`bundleSha256` 에도 CLI 파일을 포함해 변조 검사 대상에 넣는다 |
| 독립 배포 가능한 아티팩트 없음 | `pack:mcp-module` 이 `hd2lab-office-mcp-module-2.0.0.tar.gz` + `.sha256` 체크섬을 재현 가능하게 생성(외부 `tar` 없이 Node `zlib` 로 ustar+gzip) |
| 문서가 개발 checkout 의 `npm run` 방식을 안내 | 아래 2절을 **압축 해제 후 `node` 단일 실행** 절차로 전환. 개발자용 `pack:mcp-module` 과 사용자용 배포 아티팩트를 분리 |
| frozen SDK 의존성이 모호 | `frozen MCPilot0001 SDK` 는 **승인된 별도 런타임 의존성** — 번들·아카이브에 포함하지 않고(public repo 에 private 원본 금지) 설치 시 `--sdk` 로 경로만 기록한다. 미설치/비호환은 기존 `MCP_SDK_MISSING`/`MCP_SDK_INCOMPATIBLE` 유지 |
| 실기 Tauri IPC 확인 경로 없음 | 6절에 Windows/macOS 실기 설치본 체크리스트(정확한 명령 포함)를 기록. 이 컨테이너(Linux)에서는 **NOT RUN** |
| 설치/제거가 대상 경로를 무조건 `rmSync(recursive)` — 비모듈 폴더 데이터 손실 | `rmSync(targetDir, {recursive})` 제거, 매니페스트 기반 **소유권 검증** 후에만 업데이트·제거 허용, 무관 파일 보존, 실패 시 rollback(2.5절) |

선택 모듈은 Office 설치본에 **강제 번들되지 않는다**. Office(`HD2Lab Office`)는 MCP 없이 R1.3 과 똑같이 동작하고,
원할 때 선택 모듈을 별도로 설치·제거한다. private SDK(frozen `MCPilot0001`) 원본은 **복사·번들·공개하지 않는다** —
매니페스트에는 호환 범위와 필수 엔트리만 적는다.

## 2. 배포 아티팩트 · 최종 사용자 설치 (repo checkout·tsx·npm 불필요)

### 2.1 받는 것 (배포 아티팩트 후보)

| 파일 | 내용 |
| --- | --- |
| `hd2lab-office-mcp-module-2.0.0.tar.gz` | `<module>/manifest.json` · `<module>/host/office-mcp-host.mjs` · `<module>/host/office-mcp-server-child.mjs` · `<module>/cli/office-mcp-module.mjs` |
| `hd2lab-office-mcp-module-2.0.0.tar.gz.sha256` | `<64hex>  hd2lab-office-mcp-module-2.0.0.tar.gz` (BSD `shasum -a 256 -c` · GNU `sha256sum -c` 호환) |
| `manifest.json` | 아카이브 안 매니페스트의 사본(모듈 버전·엔트리포인트·파일 sha256·`bundleSha256`·Node 런타임 범위·frozen SDK 호환 범위) |

후보 아티팩트는 별도 증적 브랜치 `evidence/r20-mcp-module-artifact-<shortsha>` 의
`docs/evidence/r20-mcp-module-artifact-<shortsha>/` 에 커밋되어 원격 URL 로 내려받을 수 있다(이슈 `#86` 완료 코멘트에 URL·sha256 기재).

### 2.2 최종 사용자 절차 — Node.js `>=20.19.0` 만 필요

```bash
# 1) 체크섬 확인 (내려받은 파일과 .sha256 이 같은 디렉터리)
sha256sum -c hd2lab-office-mcp-module-2.0.0.tar.gz.sha256      # macOS: shasum -a 256 -c hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
                                                                # Windows PowerShell: (Get-FileHash -Algorithm SHA256 .\hd2lab-office-mcp-module-2.0.0.tar.gz).Hash

# 2) 압축 해제
tar -xzf hd2lab-office-mcp-module-2.0.0.tar.gz

# 3) 설치 — 표준 경로 <app_data_dir>/mcp-module 로 복사 + local.json 에 frozen SDK 경로 기록
#    --sdk: 승인된 별도 런타임 의존성인 frozen MCPilot0001 체크아웃(빌드된 dist 포함)의 절대 경로
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs install --sdk /abs/path/to/MCPilot0001

# 4) 설치 상태 확인 (매니페스트·파일 sha256·Node 버전·frozen SDK 호환 범위)
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs verify

# 5) 제거 (선택 모듈 디렉터리만 삭제)
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs uninstall
```

- `install` 은 아카이브 안 CLI 옆(`../manifest.json`)의 모듈 번들을 기본으로 쓴다(`--bundle <dir>` 로 변경 가능).
  번들의 매니페스트 모양과 파일 해시(호스트·자식·CLI 3개 + `bundleSha256`)를 먼저 검증한다. 그다음 **대상 경로 소유권**을
  검사해 없거나 빈 디렉터리이거나, 매니페스트로 이 모듈 소유가 확인된 모듈 폴더일 때만 스테이징 → 백업 스왑으로 교체한다
  (부분 설치 없음, `rmSync(targetDir, {recursive})` 없음). `local.json`(기기별 `frozenSdkDir`·설치 시각)은
  번들 매니페스트에 없다 — 같은 아카이브를 여러 기기에 설치해도 경로가 박히지 않는다.
- 설치 대상은 표준 경로 `<app_data_dir>/mcp-module` 이다. `--target <module dir>` 로 다른 위치를 지정할 수 있다.
- **데이터 보존**: 비어 있지 않은 비모듈 폴더·파일·심볼릭 링크·루트·홈 디렉터리는 `MCP_TARGET_NOT_OWNED` ·
  `MCP_TARGET_NOT_DIRECTORY` · `MCP_TARGET_PATH_UNSAFE` 로 거부하고 아무것도 쓰거나 지우지 않는다. 소유가 확인된 모듈
  폴더 안의 무관 파일(`keep.txt` 등)은 업데이트·제거 시에도 보존한다. 손상된 설치(매니페스트 무효)의 자동 복구는 없다(수동 재설치).
- `--sdk` 를 주지 않으면 `MCPILOT_DIR` 환경 변수를 기록하고, 그것도 없으면 SDK 경로 없이 설치된 채 경고
  (`MCP_SDK_MISSING`)만 남는다 — 이 상태로 호스트를 켜면 패널에 `MCP_SDK_MISSING` 이 정확히 표시된다.
- 설치 후에는 **환경 변수·소스 checkout·tsx·npm 없이** Office 가 표준 경로에서 선택 모듈을 찾아 기동한다
  (호스트는 `node <app_data_dir>/mcp-module/host/office-mcp-host.mjs --module-dir <app_data_dir>/mcp-module`).
- `verify` 는 설치가 없으면 `MCP_MODULE_NOT_INSTALLED`, 파일 변조는 `MCP_MODULE_CORRUPT`, 매니페스트 손상은
  `MCP_MODULE_MANIFEST_INVALID`, SDK 문제는 `MCP_SDK_MISSING`/`MCP_SDK_INCOMPATIBLE` 로 실패한다(종료 코드 1).
- `uninstall` 은 소유가 확인된 모듈 폴더에서 **매니페스트에 기록된 모듈 파일(+`manifest.json`·`local.json`)만** 지운다.
  무관 파일은 보존하고, 비게 된 디렉터리만 위쪽으로 정리한다(대상 루트도 비었을 때만 삭제). 미설치·빈 디렉터리면
  `NOT INSTALLED` 를 출력하고 0 으로 끝나고, 비모듈 폴더·경로 오지정은 install 과 같이 거부한다(종료 코드 1).

### 2.5 설치/제거 대상 소유권 검증 (데이터 보존)

| 대상 경로 상태 | `install` | `uninstall` |
| --- | --- | --- |
| 없음 · 빈 디렉터리 | 허용(새로 설치) | `NOT INSTALLED` (0) |
| 비어 있지 않고 매니페스트로 이 모듈(`artifact=hd2lab-office-mcp-module`, `module.id=office`) 소유 확인 | 업데이트 허용 — 모듈 파일만 교체, 무관 파일은 스테이징으로 옮겨 보존 | 제거 허용 — 기록된 모듈 파일만 삭제, 무관 파일 보존, 빈 디렉터리만 정리 |
| 비어 있지 않은 비모듈 폴더(매니페스트 없음/무효/다른 모듈) | 거부 `MCP_TARGET_NOT_OWNED` — 무변경 | 거부 `MCP_TARGET_NOT_OWNED` — 무변경 |
| 파일 경로 | 거부 `MCP_TARGET_NOT_DIRECTORY` — 무변경 | 거부 `MCP_TARGET_NOT_DIRECTORY` — 무변경 |
| 파일 시스템 루트 · 홈 디렉터리 · 심볼릭 링크 | 거부 `MCP_TARGET_PATH_UNSAFE` — 무변경 | 거부 `MCP_TARGET_PATH_UNSAFE` — 무변경 |
| 소유 설치본 내부의 관리 경로 구성요소(상위 디렉터리 포함)가 심볼릭 링크 · `realpath` 경계 탈출 · 경계 불확정 | 거부 `MCP_TARGET_PATH_UNSAFE`(`reason: symlink-component`/`boundary-escape`/`realpath-failed` 등) — 변경 전 무변경 | 거부 `MCP_TARGET_PATH_UNSAFE` — 변경 전 무변경, 링크 너머 파일 보존 |
| 손상된 설치(매니페스트 무효) | 거부(자동 `rmSync` 복구 없음) — 명시적 수동 정리 필요 | 거부 |

- 업데이트 순서: 스테이징 생성(새 모듈 파일 + 무관 파일 복사) → 기존 대상을 `<target>.backup-<pid>` 로 rename → 스테이징 rename.
  스테이징 생성·스왑·설치 후 검사 어느 단계에서 실패해도 기존 설치본은 백업에서 원위치로 되돌려진다(rollback).
  스왑 후 검사 실패 시 stderr 에 `rollback: 완료` 를 남기고 종료 코드 1.
  **rollback 실패 시**에는 성공으로 주장하지 않고 `rollback: 실패` + 보존된 백업 디렉터리 경로를 stderr 에 남기고 종료 코드 1 —
  유일한 백업 디렉터리는 삭제하지 않는다.
- 제거는 관리 파일을 백업한 뒤 지우고, 실패하면 백업에서 복원한다. 복원에 실패하면 `ok:false`·`rollback: 'failed'` 와 함께
  백업 디렉터리를 보존하고, CLI 는 `UNINSTALL FAILED: … rollback: 실패 … 백업 디렉터리를 보존했습니다: <path>` 를 출력하고 종료 코드 1.
- 스테이징·백업·실패 임시 경로(`<target>.<kind>-<pid>`)는 **새 경로**만 쓴다(기존 경로·심볼릭 링크·이전 백업을 지우거나 재사용하지 않음).
- 삭제 후 빈 디렉터리 정리는 `lstat`/`isSymbolicLink` 로 심볼릭 링크를 따라가지 않고, `realpath` 가 모듈 경계 밖인 디렉터리는 정리하지 않는다.
- 이 로직은 standalone CLI(`scripts/office-mcp-module-cli.ts`)와 개발용 installer(`scripts/office-mcp-module-installer.ts`)가
  같은 모듈을 공유한다.

### 2.3 개발자용 — 번들·아카이브 재생성 (`pack:mcp-module`)

배포 아티팩트는 소스에서 `pack:mcp-module` 로 재현한다(개발 checkout 전용).

```bash
npm ci
npm run pack:mcp-module
# → dist/mcp-module/
#     hd2lab-office-mcp-module-2.0.0/
#       manifest.json
#       host/office-mcp-host.mjs            (esbuild 번들 — 호스트 sidecar)
#       host/office-mcp-server-child.mjs    (esbuild 번들 — A office-mcp-module + 엔진, 실제 MCP 서버 child)
#       cli/office-mcp-module.mjs           (esbuild 번들 — install/verify/uninstall standalone CLI)
#     hd2lab-office-mcp-module-2.0.0.tar.gz
#     hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
#     manifest.json                         (아카이브 안 매니페스트 사본)
```

- `pack` 은 `scripts/office-mcp-module-cli.ts` 를 esbuild 로 `cli/office-mcp-module.mjs` 에 번들한다
  (node 내장 모듈 + `apps/desktop/host/install-boundary.ts` 만 포함 — esbuild·pack 로직 제외).
- 아카이브는 외부 `tar` 없이 Node `zlib` 로 만드는 ustar+gzip 이며 입력 순서·mtime·mode 를 고정한다.
- 개발 편의용 `npm run install:mcp-module -- --bundle dist/mcp-module/hd2lab-office-mcp-module-2.0.0 --sdk <경로>`,
  `verify:mcp-module`, `uninstall:mcp-module` 은 같은 로직(공유 모듈)을 쓰지만 **최종 사용자 절차는 2.2 의 `node` 단독 CLI** 다.

### 2.4 설치 경로(OS별)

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
| `MCP_MODULE_NOT_INSTALLED` | 표준 탐색 경로에 `manifest.json` 없음 | Rust · Node(`discoverInstalledModule`) · CLI `verify`/`install` | `searchedPaths`, `platform` (CLI: `moduleDir`, `reason: manifest-missing`) |
| `MCP_MODULE_MANIFEST_INVALID` | 매니페스트 읽기/JSON/모양(버전·엔트리포인트·해시 필드·안전 경로) 오류 | Rust · Node · CLI | `moduleDir`, `reason` |
| `MCP_MODULE_CORRUPT` | 엔트리 누락 · 파일 크기/sha256 불일치 · 번들 지문 불일치 | Rust(실행 전 `node:crypto` 대조) · Node(호스트/검사기/CLI) | `moduleDir`, `path`, `reason`, `expectedDigest`/`actualDigest` |
| `MCP_RUNTIME_MISSING` | Node 실행 파일 없음(런타임 의존성 누락) | Rust(`node --version`), 호스트 spawn | `node`, `requiredRange` |
| `MCP_RUNTIME_INCOMPATIBLE` | Node 버전이 `runtime.node` 범위 밖 | Rust · Node · CLI(`process.versions.node`) | `requiredRange`, `actualVersion` |
| `MCP_SDK_MISSING` | `frozenSdkDir` 미설정/경로 없음/필수 엔트리 누락/버전 읽기 실패 | Rust · Node · CLI | `reason`, `sdkDir`, `missing` |
| `MCP_SDK_INCOMPATIBLE` | frozen SDK 버전이 `frozenSdk.compatibleRange` 밖 | Rust · Node · CLI | `requiredRange`, `actualVersion`, `sdkDir` |
| `MCP_TARGET_NOT_OWNED` | (CLI `install`/`uninstall` 전용) 대상이 비어 있지 않은 비모듈 폴더(매니페스트 없음·무효·다른 모듈) | CLI `install`/`uninstall` | `targetDir`, `reason` |
| `MCP_TARGET_NOT_DIRECTORY` | (CLI `install`/`uninstall` 전용) 대상 경로가 디렉터리가 아님(파일) | CLI `install`/`uninstall` | `targetDir`, `reason` |
| `MCP_TARGET_PATH_UNSAFE` | (CLI `install`/`uninstall` 전용) 루트·홈 디렉터리·심볼릭 링크·확인 불가 경로 | CLI `install`/`uninstall` | `targetDir`, `reason` |

검증 순서(양쪽 동일): 매니페스트 → 엔트리 존재 → Node 런타임 → 파일 해시 무결성 → frozen SDK(경로·엔트리·버전 범위).
Rust 는 호스트를 **실행하기 전에** 이 검사를 마치고, 호스트 CLI(`office-mcp-host.mjs --module-dir <dir>`)도 시작 시
같은 검사를 다시 한다 — 손상·미설치·SDK 문제면 호스트를 기동하지 않고 모든 RPC 요청에 같은 오류 봉투를
돌려주는 "경계 오류 모드"로 응답한다.

### frozen SDK — 승인된 별도 런타임 의존성

- `frozen MCPilot0001 SDK`(`0.1.0-alpha`, MCP SDK `1.32.2`)는 이 저장소에 vendoring 하지 않는 **별도 런타임 의존성**이다.
  private 원본이라 번들·아카이브에 절대 포함하지 않는다(매니페스트에는 `name`·`version`·`compatibleRange`·`requiredEntries` 만 기록).
- 사용자/설치자는 호환되는 frozen 체크아웃을 준비하고 `install --sdk <절대경로>` 로 경로를 `local.json` 에 기록한다
  (`MCPILOT_DIR` 환경 변수는 개발/테스트 override 로 `local.json` 보다 우선).
- 미설치·경로 없음·엔트리 누락·버전 비호환이면 기존 코드 `MCP_SDK_MISSING`/`MCP_SDK_INCOMPATIBLE` 그대로 실패한다.
- Node.js 도 같은 별도 런타임 의존성이다 — `>=20.19.0` 미만이면 `MCP_RUNTIME_INCOMPATIBLE`, 실행 파일이 없으면 `MCP_RUNTIME_MISSING`.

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
  "files": [{ "path": "cli/office-mcp-module.mjs", "sha256": "<64hex>", "bytes": 0 },
            { "path": "host/office-mcp-host.mjs", "sha256": "<64hex>", "bytes": 0 },
            { "path": "host/office-mcp-server-child.mjs", "sha256": "<64hex>", "bytes": 0 }],
  "bundleSha256": "<정렬된 path:sha256 줄들의 sha256>",
  "runtime": { "node": ">=20.19.0" },
  "frozenSdk": { "name": "mcpilot0001", "version": "0.1.0-alpha",
                 "compatibleRange": ">=0.1.0-alpha <0.2.0", "mcpSdkVersion": "1.32.2",
                 "requiredEntries": ["packages/core/dist/index.js", "packages/transports/dist/index.js",
                                     "node_modules/@modelcontextprotocol/sdk/dist/esm/client/index.js", …] },
  "builtAt": "…", "sourceCommit": "…"
}
```

- `files` 는 독립 실행 CLI + 호스트·자식 번들 3개다(스키마 변경 없음 — CLI 는 `files[]`·`bundleSha256` 에 포함되어
  Rust·Node·CLI 의 파일 sha256 검사 대상이 된다). frozen SDK(`MCPilot0001`) 원본은 포함하지 않는다.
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

환경: Linux 컨테이너, Node v20.19.5, frozen `MCPilot0001` 체크아웃(읽기 전용), Chromium 1259.
자세한 최종 결과는 PR 본문과 이슈 `#86` 완료 코멘트에 함께 남긴다.

### BUILT / TESTED

| 검사 | 명령 | 결과 |
| --- | --- | --- |
| typecheck 전체 체인(desktop-host 포함) | `npm run typecheck` | PASS |
| production build | `npm run build` | PASS |
| 설치 경계 단위(오류 코드 7종 · 탐색 · 매니페스트 · 무결성 · semver · SDK · 하위 심볼릭 링크/realpath 경계 거부 · 롤백 실패 백업 보존) | `npx vitest run tests/core/r20-install-boundary.test.ts` | 20/20 PASS |
| 독립 배포 아티팩트(pack 산출물 · tar.gz · sha256 · 격리 압축해제 · node 단독 CLI · 오류 코드 · 비모듈 폴더 거부/보존 · 소유 모듈 업데이트/제거 보존 · 심볼릭 링크 host uninstall/install 거부·외부 파일 보존 · 롤백 실패 백업 보존 · 빈 디렉터리 정상 흐름) | `npx vitest run tests/core/r20-mcp-module-dist-artifact.test.ts` | 11/11 PASS |
| 설치 아티팩트 통합(아카이브 압축해제 → node 단독 CLI install → verify → 기본 탐색 기동·등록·연결·정지·재기동 → uninstall, 손상·SDK·미설치) | `MCPILOT_DIR=… npx vitest run tests/core/r20-install-boundary-artifact.test.ts` | 4/4 PASS |
| 컨트롤러 설치 경계 오류 표시 | `npx vitest run apps/workbench/src/lib/__tests__/r20-b-mcp-controller.test.ts` | 15/15 PASS |
| UI E2E(미설치·SDK 비호환 표시, 설치 후 해제) | `npx playwright test tests/e2e/r20-install-boundary-ui.spec.ts --workers=1` | 별도 확인 |
| GitHub Actions CI(push 후) | Windows/macOS `tauri build` 로 `mcp_host.rs` 컴파일 포함 | PR/이슈 코멘트에 run ID·SHA 기재 |

### NOT RUN

- **실제 native GUI 실행(Windows NSIS/MSI · macOS app/dmg 설치본에서 Tauri IPC 경로로 설치 경계·IPC smoke 검증)**: NOT RUN —
  이 컨테이너는 Linux 이고 macOS/Windows 실기·Tauri GUI 런타임이 없다. CI 의 `tauri build` 가 `mcp_host.rs` 컴파일과
  패키징을 실검증하지만, 설치본을 실행해 `mcp_host_call` 로 기동·승인·대표 파일 저장·종료를 확인하는 것은 실기(Owner UAT) 몫이다.
  아래 6.1 체크리스트로 확인한다.
- **Tauri `app.path().app_data_dir()`/`resource_dir()` 실제 반환값 확인**: NOT RUN(실기 필요). 규칙은 Tauri 문서와
  같은 `데이터 디렉터리/io.hd2lab.office` 이며, Node 쪽(`resolveAppDataDir`)과 같은 표를 쓴다.
- **실제 소비자 레포(`HDAI/HD2AI`, `CHAI/CH2AI`) 실연결 · 실모델(LLM) E2E · 실제 키/운영 데이터**: NOT RUN(불변).
- **frozen `MCPilot0001` 수정**: 없음(읽기 전용 사용).

### 6.1 실기 확인 체크리스트 — Windows / macOS Office 설치본 + 선택 모듈 (Tauri IPC smoke)

격리된 사용자 계정(또는 새 프로필)에서 수행한다. 기존 사용자 앱 데이터를 건드리지 않는다.

1. **Office 설치본 실행** — Windows NSIS/MSI 또는 macOS app/dmg 설치본을 실행 → Workbench `MCP 연동…` 패널 →
   `mcp-host-status` 가 `MCP_MODULE_NOT_INSTALLED` 인지 확인(거짓 연결 없음).
2. **아티팩트 체크섬 대조** — 이슈 `#86` 완료 코멘트의 URL·sha256 과 내려받은 파일을 대조한다.
   - macOS: `shasum -a 256 -c hd2lab-office-mcp-module-2.0.0.tar.gz.sha256`
   - Windows PowerShell: `Get-FileHash -Algorithm SHA256 .\hd2lab-office-mcp-module-2.0.0.tar.gz`
3. **압축 해제** — `tar -xzf hd2lab-office-mcp-module-2.0.0.tar.gz` → `hd2lab-office-mcp-module-2.0.0/{manifest.json,host/,cli/}`.
4. **frozen SDK 준비** — 승인된 `MCPilot0001` 빌드 체크아웃(매니페스트 `frozenSdk.requiredEntries` 존재)의 절대 경로를 확인한다.
5. **Node 확인** — `node --version` 이 `v20.19.0` 이상인지 확인.
6. **설치** — `node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs install --sdk <MCPilot0001 절대경로>` →
   `INSTALLED hd2lab-office-mcp-module` 출력(표준 경로: Windows `%APPDATA%\io.hd2lab.office\mcp-module`,
   macOS `~/Library/Application Support/io.hd2lab.office/mcp-module`).
7. **검증** — `node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs verify` → `VERIFY OK hd2lab-office-mcp-module`.
8. **Tauri IPC smoke** — Office 재실행(환경 변수 미설정) → `MCP 연동…` → 모듈 등록(`ACTIVE`, 124도구) → 연결(`connected`) →
   승인 상자에서 **허용/거절** 각 1회 → 대표 파일 열기·저장(문서 무변경 확인 포함) → 앱 종료 → 재실행 → 연결 복구 확인.
9. **오류 경계 확인** — `node ... cli/office-mcp-module.mjs uninstall` → 패널 새로고침 → `MCP_MODULE_NOT_INSTALLED`.
   `--sdk` 없이 설치 → `MCP_SDK_MISSING` 표시. 호환 범위 밖 SDK → `MCP_SDK_INCOMPATIBLE`.
   Node < 20.19.0 → `MCP_RUNTIME_INCOMPATIBLE`, PATH 에 node 없음 → `MCP_RUNTIME_MISSING`.
   합성 비모듈 폴더(`keep.txt` 1개)에 `--target <폴더>` 로 `install`·`uninstall` → `MCP_TARGET_NOT_OWNED` 거부 + `keep.txt` 보존.
10. **기록** — OS·설치본 파일명, 아카이브 sha256, 각 단계 명령 출력, 패널 스크린샷을 이슈 `#86` 에 첨부한다.
