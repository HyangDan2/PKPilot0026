# R2.0 P1-1 선택 모듈 독립 배포 아티팩트 후보 — `hd2lab-office-mcp-module-2.0.0` (설치 경로 데이터 보존 교정)

- 이슈: `HyangDan2/PKPilot0026#86` (초설이 독립 delta QA `#issuecomment-8057421726` 후속 — 설치/제거 경로 데이터 보존 교정)
- 소스(증적 브랜치 부모): `feat/r20-fix-b-safe-target` @ **`06dc5bcc357a5f190ec7878791bd96e8a1a2852e`** (base `feat/r20-fix-b-dist-artifact` `433a96c`, PR `#96`)
- 증적 브랜치: `evidence/r20-mcp-module-artifact-06dc5bc` — **DO NOT MERGE / 정식 Release·tag 아님** (후보 아티팩트 확인용)
- 빌드: `npm run pack:mcp-module` (Node v24.11.0) · `manifest.json` `builtAt` 2026-12-25T11:02:48.586Z
- private frozen SDK(`MCPilot0001`) 원본 미포함 — 매니페스트에는 호환 범위·`requiredEntries` 만 기록

## 파일

| 파일 | bytes | sha256 |
| --- | ---: | --- |
| `hd2lab-office-mcp-module-2.0.0.tar.gz` | 586518 | `99fc07755c4e8e642aac3c3861ee429bb3c00e3e6a71372820a3fc99324773ad` |
| `hd2lab-office-mcp-module-2.0.0.tar.gz.sha256` | 104 | `296b604d2f6ec1147a8b514b5012071894de9fd6aa4ad1e106ed5bac8fbc2d0d` |
| `manifest.json` | 1705 | `5b1197068ab4164c933729239c581410a545f9173568c3cdaadbf4378903f9a8` |

`hd2lab-office-mcp-module-2.0.0.tar.gz.sha256` 내용:

```
99fc07755c4e8e642aac3c3861ee429bb3c00e3e6a71372820a3fc99324773ad  hd2lab-office-mcp-module-2.0.0.tar.gz
```

## 바로 내려받기 (원격 URL)

- https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-06dc5bc/docs/evidence/r20-mcp-module-artifact-06dc5bc/hd2lab-office-mcp-module-2.0.0.tar.gz
- https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-06dc5bc/docs/evidence/r20-mcp-module-artifact-06dc5bc/hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
- https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-06dc5bc/docs/evidence/r20-mcp-module-artifact-06dc5bc/manifest.json

예:

```bash
curl -fLO https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-06dc5bc/docs/evidence/r20-mcp-module-artifact-06dc5bc/hd2lab-office-mcp-module-2.0.0.tar.gz
curl -fLO https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-06dc5bc/docs/evidence/r20-mcp-module-artifact-06dc5bc/hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
sha256sum -c hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
```

## 아카이브 내용 (4 파일)

```
hd2lab-office-mcp-module-2.0.0/manifest.json
hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs          (standalone ESM CLI — install/verify/uninstall, 소유권 검증 포함)
hd2lab-office-mcp-module-2.0.0/host/office-mcp-host.mjs           (호스트 sidecar)
hd2lab-office-mcp-module-2.0.0/host/office-mcp-server-child.mjs   (MCP 서버 child)
```

매니페스트 `bundleSha256`: `29d9bc4b8ad38c024b58097d13cb41cbf3a2b88924ea9567126ce470aaa1bbff`

| 파일 | bytes | sha256 |
| --- | ---: | --- |
| `cli/office-mcp-module.mjs` | 43278 | `177f7aef900e2c45f033023411fb12ce3d9dab5cfa9dea4bc2c83e84a2a73893` |
| `host/office-mcp-host.mjs` | 65454 | `8dc1e694e511743aa62e256566e7b88dfed3d60e1c1eae2b8e0d21171314b1ab` |
| `host/office-mcp-server-child.mjs` | 2475479 | `56ee1a87af4fcbc016be0e3ebb4c194371ff60cfa3087bf4d3f19ef3663c8484` |

## 사용자 설치 절차 (압축 해제 후 `node` 단독 — repo/tsx/npm 불필요)

Node.js `>=20.19.0` 과 승인된 frozen `MCPilot0001` 체크아웃(별도 런타임 의존성)만 필요하다.

```bash
tar -xzf hd2lab-office-mcp-module-2.0.0.tar.gz
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs install --sdk /abs/path/to/MCPilot0001
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs verify
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs uninstall
```

- **데이터 보존**: `install`/`uninstall` 은 대상 경로의 모듈 소유권(매니페스트)을 확인한 뒤에만 동작한다. 비어 있지 않은 비모듈 폴더·파일·심볼릭 링크·루트·홈은 `MCP_TARGET_NOT_OWNED`/`MCP_TARGET_NOT_DIRECTORY`/`MCP_TARGET_PATH_UNSAFE` 로 거부하고 아무것도 지우지 않는다. 소유 모듈 폴더 안의 무관 파일은 업데이트·제거 시에도 보존하며, 업데이트 실패 시 rollback 한다.
- 절차·상태 코드·실기 확인 체크리스트: `docs/engineering-b/r20-install-boundary/README.md` (소스 브랜치와 동일).
