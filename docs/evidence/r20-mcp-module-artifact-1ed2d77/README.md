# R2.0 P1-1 선택 모듈 독립 배포 아티팩트 후보 — `hd2lab-office-mcp-module-2.0.0` (관리 경로 하위 심볼릭 링크·경계 검증 교정)

- 이슈: `HyangDan2/PKPilot0026#86` (초설이 독립 delta QA `#issuecomment-8064955800` 후속 — 관리 경로 하위 심볼릭 링크·realpath 경계 검증 교정)
- 소스(증적 브랜치 부모): `feat/r20-fix-b-symlink-boundary` @ **`1ed2d77ed018092aa0465f6eb676f989ed1fdce0`** (base `feat/r20-fix-b-safe-target` `06dc5bc`, PR `#97`)
- 증적 브랜치: `evidence/r20-mcp-module-artifact-1ed2d77` — **DO NOT MERGE / 정식 Release·tag 아님** (후보 아티팩트 확인용)
- 빌드: `npm run pack:mcp-module` (Node v24.11.0) · `manifest.json` `builtAt` 2026-12-25T13:11:32.090Z
- private frozen SDK(`MCPilot0001`) 원본 미포함 — 매니페스트에는 호환 범위·`requiredEntries` 만 기록

## 파일

| 파일 | bytes | sha256 |
| --- | ---: | --- |
| `hd2lab-office-mcp-module-2.0.0.tar.gz` | 587909 | `dd269c63ccb71c9f8e5ae44fe57893c7c27ecd9f771073159440a048d3717d31` |
| `hd2lab-office-mcp-module-2.0.0.tar.gz.sha256` | 104 | `59c22d6c2964a91b7cdeff8d304b22f3ab6bb793335a040f77cdcab9c098ef56` |
| `manifest.json` | 1705 | `070e3191d79be27c5796be99c1e8fac07c437129b1e149a0cf384d388959b08e` |

`hd2lab-office-mcp-module-2.0.0.tar.gz.sha256` 내용:

```
dd269c63ccb71c9f8e5ae44fe57893c7c27ecd9f771073159440a048d3717d31  hd2lab-office-mcp-module-2.0.0.tar.gz
```

## 바로 내려받기 (원격 URL)

- https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-1ed2d77/docs/evidence/r20-mcp-module-artifact-1ed2d77/hd2lab-office-mcp-module-2.0.0.tar.gz
- https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-1ed2d77/docs/evidence/r20-mcp-module-artifact-1ed2d77/hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
- https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-1ed2d77/docs/evidence/r20-mcp-module-artifact-1ed2d77/manifest.json

예:

```bash
curl -fLO https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-1ed2d77/docs/evidence/r20-mcp-module-artifact-1ed2d77/hd2lab-office-mcp-module-2.0.0.tar.gz
curl -fLO https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-1ed2d77/docs/evidence/r20-mcp-module-artifact-1ed2d77/hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
sha256sum -c hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
```

## 아카이브 내용 (4 파일)

```
hd2lab-office-mcp-module-2.0.0/manifest.json
hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs          (standalone ESM CLI — install/verify/uninstall, 하위 심볼릭 링크·realpath 경계 검증 포함)
hd2lab-office-mcp-module-2.0.0/host/office-mcp-host.mjs           (호스트 sidecar)
hd2lab-office-mcp-module-2.0.0/host/office-mcp-server-child.mjs   (MCP 서버 child)
```

매니페스트 `bundleSha256`: `99f5d22b3ccd41da35e5941739ef15bbe9baedf19f9a0ffe4008d26e511c32fa`

| 파일 | bytes | sha256 |
| --- | ---: | --- |
| `cli/office-mcp-module.mjs` | 53574 | `547beef9d8bd8c2e4c2f9db6e7d88c014eb948de67b51496f95e8c7d9c6313ab` |
| `host/office-mcp-host.mjs` | 65483 | `835622f0b79cfc5756e5ef3ed7a3f6d8245f729c5c9ebd623d645c9ba0d4b5d5` |
| `host/office-mcp-server-child.mjs` | 2475479 | `56ee1a87af4fcbc016be0e3ebb4c194371ff60cfa3087bf4d3f19ef3663c8484` |

## 사용자 설치 절차 (압축 해제 후 `node` 단독 — repo/tsx/npm 불필요)

Node.js `>=20.19.0` 과 승인된 frozen `MCPilot0001` 체크아웃(별도 런타임 의존성)만 필요하다.

```bash
tar -xzf hd2lab-office-mcp-module-2.0.0.tar.gz
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs install --sdk /abs/path/to/MCPilot0001
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs verify
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs uninstall
```

- **데이터 보존 · 경계 검증**: `install`/`uninstall` 은 대상 경로의 모듈 소유권(매니페스트)을 확인한 뒤에만 동작한다. 소유 확인된 설치본 내부의 관리 경로 구성요소(상위 디렉터리 포함)가 심볼릭 링크이거나 `realpath` 가 모듈 경계 밖이면 변경 전에 `MCP_TARGET_PATH_UNSAFE` 로 거부하고 링크 너머 파일을 건드리지 않는다. 비모듈 폴더·파일·심볼릭 링크·루트·홈은 `MCP_TARGET_NOT_OWNED`/`MCP_TARGET_NOT_DIRECTORY`/`MCP_TARGET_PATH_UNSAFE` 로 거부한다. 소유 모듈 폴더 안의 무관 파일은 업데이트·제거 시에도 보존하며, 업데이트 실패 시 rollback 한다. 롤백 복원에 실패하면 성공을 주장하지 않고 non-zero 실패로 보고하며 백업 디렉터리를 보존한다.
- 절차·상태 코드·실기 확인 체크리스트: `docs/engineering-b/r20-install-boundary/README.md` (소스 브랜치와 동일).
