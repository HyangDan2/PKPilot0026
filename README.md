# PKPilot0026 — Office Standalone R1.0

HD2Lab Office Standalone: 브라우저·데스크톱(Tauri)에서 동작하는 오피스 문서(XLSX·PPTX·DOCX) 워크벤치.

- 제품 트랙: **Office Standalone R1.0**
- 저장소 역할: 모노레포 (npm workspaces)
- 기본 브랜치: `main` (PO 승인 전까지 `beta`만 사용)
- 현재 기준선: `WO-0000B — Repository Bootstrap & Product Foundation`

## 구성

| 경로 | 소유 | 내용 |
| --- | --- | --- |
| `packages/contracts` | Pickle A | 문서 모델 계약(placeholder) |
| `packages/core` | Pickle A | 공용 코어 파이프라인(placeholder) |
| `packages/opc` | Pickle A | OPC(ZIP/관계) 계층(placeholder) |
| `packages/pptx` | Pickle A | PPTX 리더/라이터(placeholder) |
| `packages/docx` | Pickle A | DOCX 리더/라이터(placeholder) |
| `packages/xlsx` | Pickle B | XLSX 리더/라이터 + ExcelJS PoC |
| `apps/workbench` | Pickle B | React + Vite 정적 웹 워크벤치 |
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
npm run test:e2e    # Playwright 스모크 (build 결과물 대상)
```

## 라이선스

저장소 코드는 사내 프로젝트 자산입니다. 사용 OSS 후보의 라이선스는
[`docs/engineering-b/wo-0000/ENGINEERING_REPORT.md`](docs/engineering-b/wo-0000/ENGINEERING_REPORT.md)에 정리되어 있습니다.
