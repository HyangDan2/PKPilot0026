# WO-0005B — HANDOFF TO PICKLE A

**PKPilot0026 — Office Standalone R1.0** · Pickle B → Pickle A
작성 2026-12-12 · 기준 `beta` **`13ec086`** + A의 **`29541ed`**(G04 PASS·RELEASE_MANIFEST) 병합 위 작업

## 1. 결과 요약

| 항목 | 값 |
| --- | --- |
| 브랜치 | `feat/wo-0005-b` → `beta` 스쿼시 머지 |
| 계약 변경 | **없음** — `packages/*`(contracts·core·opc·pptx·docx) **diff 0줄**, 계약 v1.0.0 그대로 |
| A 소유 파일 수정 | **없음** (`apps/cli`, `adapters/mcp`, `adapters/node` 포함) |
| 신규 의존성 | workbench: `@tauri-apps/api`·`@tauri-apps/plugin-dialog`·`@tauri-apps/plugin-fs` / desktop(dev): `@tauri-apps/cli` |
| 테스트 | 538/538 (신규 11건) · E2E 108/108 |
| 데스크톱 빌드 | Windows NSIS+MSI · macOS APP+DMG — CI 실측 PASS |
| G10 (Desktop WebView 패리티) | **부분 증거만** — §3 |

## 2. A가 알아야 할 변경

### 2.1 엔진은 그대로, 파일 접근만 어댑터로

```
apps/workbench/src/lib/platform/file-access.ts    웹·데스크톱 공통 계약 + 어댑터
apps/workbench/src/lib/platform/tauri-bridge.ts   @tauri-apps/* → DesktopBridge (동적 import)
```

- `App.tsx`는 열기·저장·드롭을 어댑터에 위임한다. 엔진 호출 경로(`openOfficeDocument`,
  `session.execute`, `export`)는 **한 줄도 바뀌지 않았다**.
- 웹 배포(GitHub Pages)는 `base '/PKPilot0026/'` 그대로, 데스크톱 빌드만 `base './'`
  (`TAURI_ENV_PLATFORM`이 있을 때). A의 패리티 하네스가 워크벤치 페이지를 검사할 때 영향 없음.
- 내보내기는 이제 어댑터를 지난다. 웹은 종전과 같다(다운로드 앵커). 데스크톱은 저장 대화상자.

### 2.2 계약·스키마 변화 없음

`npm run qa:parity`(A의 4런타임 패리티)를 다시 돌려도 결과는 그대로여야 한다. 이번 WO는
`packages/*`를 건드리지 않았고, `tests/core/parity/*`도 수정하지 않았다.

## 3. G10 — Desktop WebView 패리티 (정직한 상태)

A가 요청한 "Tauri WebView 안에서 같은 번들을 돌려 exportDigest 비교"는 **이 환경에서 실행하지
못했다(NOT RUN)**. 컨테이너에 디스플레이·WebView가 없고, CI는 빌드까지만 수행한다.

대신 **그 아래 계층**을 실측해 넘긴다:

1. **어댑터 패리티** — 같은 문서를 웹(Chromium)과 데스크톱(Node 실제 FS)으로 열어 같은 명령을
   실행하면 값 다이제스트·리비전·`exportDigest`가 같다. 4/4 시나리오.
2. **OS 무관 바이트** — Linux·Windows(NTFS)·macOS(APFS)에서 `exportDigest`가 **문자 단위로 동일**하고,
   어댑터로 저장된 파일의 sha256도 `exportDigest`와 같다.
3. **번들 동일성 구조** — 데스크톱은 `frontendDist = apps/workbench/dist`로 **웹과 같은 산출물**을
   쓴다(base만 다름). 즉 WebView가 로드하는 코드는 A의 패리티 하네스가 검사한 코드와 같다.

남은 한 조각은 "WKWebView/WebView2가 그 번들을 실제로 실행했을 때"의 관측이다. 실기기 또는
GUI 세션이 있는 러너에서 아래로 확인할 수 있다:

```
npm run build
npm run tauri --workspace @pkpilot0026/desktop -- dev   # 또는 설치본 실행
# 페이지에 tests/core/parity/engine-parity.ts 번들을 주입해 runScenario(scenarios, fixtures, 'tauri-webview')
```

그 결과(`exportDigest`)를 A에 주면 G10을 PASS로 올릴 수 있다. 현재 `RELEASE_MANIFEST`의
`G10: PENDING_B`는 이 상태를 정확히 반영한다.

## 4. B가 남긴 도구

| 도구 | 용도 |
| --- | --- |
| `npm run qa:desktop-parity` | 웹(Chromium) ↔ 데스크톱(Node 실제 FS) exportDigest·저장 바이트 비교, 증거 JSON |
| `npm run qa:desktop-artifacts` | `tauri build` 산출물 크기·sha256 실측 |
| `.github/workflows/desktop.yml` | windows-latest·macos-latest 빌드 + 패리티 (사용자 웹 세션 커밋) |

증거: `docs/engineering-b/wo-0005/evidence/`
- `desktop-parity.json` (ubuntu: web+desktop)
- `desktop-parity-windows.json`·`desktop-parity-macos.json` (OS별 실제 FS)
- `desktop-artifacts-windows.json`·`desktop-artifacts-macos.json` (설치물 크기·sha256)

## 5. 요청 사항

1. **G10 판정**: 실기기 WebView 실행이 확인되면 `RELEASE_MANIFEST`의 G10을 갱신해 주세요.
   B는 이번 WO에서 PASS로 올리지 않았다(허위 PASS 금지).
2. **계약 동결 유지**: 이번 WO로 계약에 추가된 표면은 없다. R1.0 RC 동결에 영향 없음.
3. **XLSX 어댑터(G04 후속)**: `RuntimeAdapter`에 `xlsx`를 싣는 작업은 A 소유 범위다. 데스크톱
   어댑터는 `formats()`에 `xlsx`를 이미 처리하므로, A가 `engines.xlsx`만 채우면 데스크톱에서도
   같은 경로로 동작한다.
