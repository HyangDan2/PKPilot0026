# R2.0 P1-1 선택 모듈 독립 배포 아티팩트 후보 — `hd2lab-office-mcp-module-2.0.0`

- 이슈: `HyangDan2/PKPilot0026#86` (초설이 독립 delta QA / Acting PO `#issuecomment-8049794871` 후속)
- 소스(증적 브랜치 부모): `feat/r20-fix-b-dist-artifact` @ **`433a96cdd35adbf16d570ac53ffaefb52bb1e086`**
- 증적 브랜치: `evidence/r20-mcp-module-artifact-433a96c` — **DO NOT MERGE / 정식 Release·tag 아님** (후보 아티팩트 확인용)
- 빌드: `npm run pack:mcp-module` (Node v20.19.5) · `manifest.json` `builtAt` 2026-12-25T05:03:47.267Z
- private frozen SDK(`MCPilot0001`) 원본 미포함 — 매니페스트에는 호환 범위·`requiredEntries` 만 기록

## 파일

| 파일 | bytes | sha256 |
| --- | ---: | --- |
| `hd2lab-office-mcp-module-2.0.0.tar.gz` | 583892 | `aa346b7ad81589bf1a4fe461ed4d846eb12795eeab92389fa9aff04447f97495` |
| `hd2lab-office-mcp-module-2.0.0.tar.gz.sha256` | 104 | `931d39bed6c4fb2a4cef6f308673dca2a2673a1e0e408abc53d6ba2de06db0a9` |
| `manifest.json` | 1705 | `b3c21e5d20b84ac566a1438872abd394573623df05ae2f68288effbc09d1e237` |

`hd2lab-office-mcp-module-2.0.0.tar.gz.sha256` 내용:

```
aa346b7ad81589bf1a4fe461ed4d846eb12795eeab92389fa9aff04447f97495  hd2lab-office-mcp-module-2.0.0.tar.gz
```

## 바로 내려받기 (원격 URL)

- https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-433a96c/docs/evidence/r20-mcp-module-artifact-433a96c/hd2lab-office-mcp-module-2.0.0.tar.gz
- https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-433a96c/docs/evidence/r20-mcp-module-artifact-433a96c/hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
- https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-433a96c/docs/evidence/r20-mcp-module-artifact-433a96c/manifest.json

예:

```bash
curl -fLO https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-433a96c/docs/evidence/r20-mcp-module-artifact-433a96c/hd2lab-office-mcp-module-2.0.0.tar.gz
curl -fLO https://raw.githubusercontent.com/HyangDan2/PKPilot0026/evidence/r20-mcp-module-artifact-433a96c/docs/evidence/r20-mcp-module-artifact-433a96c/hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
sha256sum -c hd2lab-office-mcp-module-2.0.0.tar.gz.sha256
```

## 아카이브 내용 (4 파일)

```
hd2lab-office-mcp-module-2.0.0/manifest.json
hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs          (standalone ESM CLI — install/verify/uninstall)
hd2lab-office-mcp-module-2.0.0/host/office-mcp-host.mjs           (호스트 sidecar)
hd2lab-office-mcp-module-2.0.0/host/office-mcp-server-child.mjs   (MCP 서버 child)
```

매니페스트 `bundleSha256`: `7e4109be18ccb473256e12b78c09cb3be699c2a6d4050c7c54c5f80abda6e0fe`

| 파일 | bytes | sha256 |
| --- | ---: | --- |
| `cli/office-mcp-module.mjs` | 28095 | `a3fc3a9ee483d982c231a31b618b2b479d5fc22745284af605e97260db7d08d7` |
| `host/office-mcp-host.mjs` | 65423 | `0f05f1b9cb530c17836963f9d3e8fdf557ef5a1ba274674d57ebce8c024ecf4d` |
| `host/office-mcp-server-child.mjs` | 2475479 | `56ee1a87af4fcbc016be0e3ebb4c194371ff60cfa3087bf4d3f19ef3663c8484` |

## 사용자 설치 절차 (압축 해제 후 `node` 단독 — repo/tsx/npm 불필요)

Node.js `>=20.19.0` 과 승인된 frozen `MCPilot0001` 체크아웃(별도 런타임 의존성)만 필요하다.

```bash
tar -xzf hd2lab-office-mcp-module-2.0.0.tar.gz
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs install --sdk /abs/path/to/MCPilot0001
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs verify
node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs uninstall
```

절차·상태 코드·실기 확인 체크리스트: `docs/engineering-b/r20-install-boundary/README.md` (소스 브랜치와 동일).
