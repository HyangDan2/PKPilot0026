# WO-0005B — QA REPORT

**PKPilot0026 — Office Standalone R1.0** · Pickle B · Gate **B5**
작성 2026-12-12 · 착수 `beta` **`13ec086`** → A의 `29541ed`(G04 PASS·RELEASE_MANIFEST) 병합 위에서 검증 · 브랜치 `feat/wo-0005-b`

## 1. 게이트 판정

| 검사 | 결과 | 증거 |
| --- | --- | --- |
| `npm run typecheck` | **PASS** (packages · node · apps · adapters · cli) | §3 |
| `npm test` (Vitest) | **PASS 538/538** · 48 files — WO-0005B 신규 11건 | §3.1 |
| `npm run qa:ooxml` | **PASS** 48 긍정 + 1 부정 통제 | §3.2 |
| `npm run test:e2e` (Playwright) | **PASS 111/111** · 10 files (어댑터 실제 경로 3건 포함) | §3.3 |
| `npm run build` | **PASS** (Vite production) | §3 |
| `npm run qa:desktop-parity` | **PASS 4/4** — 웹(Chromium) vs 데스크톱(Node 실제 FS) exportDigest·저장 바이트 동일 | §4 |
| CI `Desktop (Tauri)` — parity (ubuntu) | **PASS** | §4.2 |
| CI `Desktop (Tauri)` — windows-latest 빌드 | **PASS** (NSIS `.exe`·MSI) | §5 |
| CI `Desktop (Tauri)` — macos-latest 빌드 | **PASS** (`app`·`dmg`) | §5 |
| CI `CI` — Node 20/24 typecheck·test·build | **PASS** | §6 |
| CI `CI` — Playwright smoke | **PASS** | §6 |
| GUI 실제 기동(창 표시) | **NOT RUN** | §7 |
| 설치→첫 실행, 기동시간·RAM | **NOT RUN** | §7 |
| 코드 서명·공증 | **NOT RUN** | §7 |
| Tauri WebView 안에서의 엔진 패리티(G10) | **NOT RUN** | §7 |

**Gate B5 판정: PASS(빌드·패리티)** — 실행 항목은 NOT RUN으로 분리 기록(허위 PASS 없음).

## 2. 환경

| 항목 | 값 |
| --- | --- |
| 로컬 OS | Linux (Debian 계열 컨테이너) · Node v24.11.0(로컬) / 20·24(CI) |
| Rust | 로컬 툴체인 없음(빌드는 CI) · CI `stable` |
| 브라우저 | Playwright Chromium headless shell 1259 (E2E·패리티 웹 런타임) |
| CI 러너 | ubuntu-latest · windows-latest(x64) · macos-latest(arm64) |

## 3. 로컬 검증

### 3.1 Vitest — 538/538 (48 files)

- `tests/core/gate-b5.test.ts` 신규 11건:
  - 웹 어댑터 계약(선택→바이트, 저장→다운로드, digest=sha256)·취소
  - 데스크톱 어댑터(대화상자 경로 읽기·쓰기, 저장 취소 시 파일 미생성)
  - 드롭(txt 무시·docx만 열기·구독 해제)
  - 파일 이름 유틸(확장자·필터·Windows/POSIX basename)
  - **패리티 2건**(pptx·docx): 같은 명령·`compareRunners` 차이 0·저장 바이트 sha256 = `exportDigest`
  - Tauri 설정 계약 3건(frontendDist·번들·아이콘 / CSP / FS 스코프)

### 3.2 OOXML 오라클

`qa:ooxml` — 긍정 통제 48건 + 부정 통제 1건 통과(WO-0005B는 엔진을 건드리지 않았고 회귀 없음).

### 3.3 E2E 111/111

웹 경로 회귀 확인이 목적이다. 열기(`data-testid=file-input`), 저장(다운로드), 드롭, 반응형,
보안 라우트 모니터가 모두 통과했다 — `FileAccessAdapter` 리팩터링이 웹 동작을 바꾸지 않았다.

추가: `tests/e2e/wo-0005b-desktop-adapter.spec.ts` — 사용자가 실제로 누르는 **열기 버튼 →
OS 파일 선택기(filechooser) → 열기 → 저장(다운로드)** 경로 3건. 그중 하나는 선택을 **2.2초 미룬 뒤**
파일을 고르는 회귀 테스트다(Muse `MUSE-QF-20261212-001` F03: 1,200ms 취소 추정 제거 검증). 기존 E2E는 숨은 input에 직접
파일을 넣어 이 경로를 지나지 않았다. WO-0005B로 열기가 어댑터를 지나게 되면서 처음 생긴
경로라 실제 선택기로 검증한다(원본 바이트와 같은 파일이 떨어지는 것까지 확인).

## 4. 파일 접근 패리티 (B509)

### 4.1 로컬 (Linux)

`node docs/engineering-b/wo-0005/tools/desktop-parity.mjs` → 4/4 `webSame=true`,
`stored==export=true`. 증거 `docs/engineering-b/wo-0005/evidence/desktop-parity.json`.

### 4.2 CI

- ubuntu: 웹(Chromium) + Node 실제 FS — 4/4 일치, 아티팩트 `desktop-parity-evidence`
- windows-latest / macos-latest: Node 실제 FS 증거(`desktop-parity-windows.json`·`desktop-parity-macos.json`)
  — 각 OS의 경로 구분자·드라이브 문자·대소문자·유니코드 파일명 처리 실측
- 세 OS의 `exportDigest`가 **동일**(pptx `72393e4b3f2c…`·`fadf6cc411ea…`, docx `79fb1291e654…`·`9b68a49caf86…`)이고
  저장 파일 sha256 = `exportDigest`(전건)

## 5. CI 데스크톱 빌드 (B507·B508)

`.github/workflows/desktop.yml`, 실제 런 `Desktop (Tauri)` **48871364239** (head `7b7d106`).

| 러너 | 번들 | 결과 | 아티팩트 크기 |
| --- | --- | --- | --- |
| windows-latest x64 | nsis, msi | **PASS** | `.exe` 3,255,031 B (3.10 MiB) · `.msi` 3,764,224 B (3.59 MiB) · 합계 7,019,255 B |
| macos-latest arm64 | app, dmg | **PASS** | `.app` 5,703,418 B (5.44 MiB) · `.dmg` 3,608,152 B (3.44 MiB) · 합계 9,311,570 B |

증거 JSON: `desktop-artifacts-windows.json`·`desktop-artifacts-macos.json`(sha256 포함, CI 아티팩트).

## 6. CI 본선(기존 파이프라인)

PR에서 `CI`(Node 20·24 typecheck/test/build + Playwright smoke)와 `OOXML Schema Oracle`이 모두 통과해
WO-0005B 변경이 기존 게이트를 깨지 않았음을 확인했다.

## 7. NOT RUN — 실행하지 못한 항목

| 항목 | 이유 / 다음 단계 |
| --- | --- |
| GUI 창 표시·상호작용 | 컨테이너에 디스플레이·WebView 없음. 실기기(Windows/macOS)에서 설치 후 확인 필요 |
| 기동 시간·RAM·유휴 CPU | 실기기 계측 필요 |
| 설치 관리자 실행→설치→첫 실행 | 실기기 필요 |
| 코드 서명·공증 | 인증서 없음. R2.0 배포 전 결정 |
| WebView 엔진 패리티(G10) | GUI 세션에서 하네스 실행 필요. A에 현재 증거 범위를 인계(§HANDOFF) |

## 8. 재현 방법

```bash
npm ci
npm run typecheck && npm test && npm run qa:ooxml && npm run build && npm run test:e2e
npm run qa:desktop-parity                  # 웹(Chromium) ↔ Node 실제 FS
npm run tauri --workspace @pkpilot0026/desktop -- build   # 호스트 OS에서 패키징
```

CI는 PR마다 `.github/workflows/desktop.yml`로 Windows/macOS 빌드와 패리티를 자동 수행한다.
