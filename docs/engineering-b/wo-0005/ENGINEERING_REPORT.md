# WO-0005B — ENGINEERING REPORT

**PKPilot0026 — Office Standalone R1.0** · Desktop & Platform Integration / Pickle B
작성 2026-12-12 · 기준 `origin/beta` = **`13ec086`** (WO-0004B까지) 위에 A의 `29541ed`(G04 PASS·RELEASE_MANIFEST)를 병합해 통합
범위: **WO-0005B — Tauri Desktop Standalone (B501~B510, Gate B5)**

## 1. 요약

| 항목 | 결과 |
| --- | --- |
| Tauri v2 셸 | **완성** — `apps/desktop`, 플러그인 2종(dialog·fs), capability 스코프, 아이콘·번들 설정 |
| 플랫폼 어댑터 | **분리 완료** — 웹/데스크톱 공통 `FileAccessAdapter`, 앱 코드의 런타임 분기 **1곳** |
| Office 로직 in Rust | **0줄** — Rust는 WebView·대화상자·파일 권한만 담당 |
| 오프라인 | 외부 요청 0 · 로컬 HTTP 서버 없음(`tauri://` + `frontendDist`) · CSP `default-src 'self'` |
| Windows 패키징 | **PASS** — CI windows-latest에서 NSIS `.exe` 3.10 MiB · MSI 3.59 MiB 빌드 |
| macOS 패키징 | **PASS/NOT RUN 구분** — CI macos-latest 결과 §7 |
| 파일 접근 패리티 | **PASS 4/4 시나리오** — Chromium(웹) ↔ Node 실제 FS(데스크톱) 동일 exportDigest·저장 바이트 |
| 단위 테스트 | **538/538** (48파일) — WO-0005B 신규 **11건**(`tests/core/gate-b5.test.ts`) |
| GUI 실제 기동·RAM·기동시간 | **NOT RUN** — 이 컨테이너에 데스크톱 세션·WebView가 없다. CI는 빌드까지만 수행 |
| Gate B5 종합 | **PASS(빌드·패리티)** + GUI 실행 항목 **NOT RUN** 명시 |

핵심 결론: 웹과 데스크톱은 **같은 React UI·같은 TypeScript Office 엔진 번들**을 쓴다. 다른 것은
파일을 얻고 내보내는 방법뿐이고, 그 차이는 `apps/workbench/src/lib/platform/file-access.ts`의
어댑터 하나에 갇혀 있다. 같은 문서를 두 경로로 열어 같은 명령을 돌리면 값 다이제스트·리비전·
`exportDigest`·저장된 바이트의 sha256이 모두 같다(§6).

## 2. 아키텍처 결정

### 2.1 런타임 분기는 한 곳

```
apps/workbench (React UI + XLSX/PPTX/DOCX 엔진)
        │  open / save / drop
        ▼
lib/platform/file-access.ts        ← 계약(FileAccessAdapter) + 웹·데스크톱 어댑터 (순수 TS)
        │
        ├── web:  숨은 input + 다운로드 앵커
        └── desktop: lib/platform/tauri-bridge.ts ─ dialog.open/save · fs.readFile/writeFile · onDragDropEvent
                                                    (모두 동적 import, 첫 사용 시 초기화)
```

- `App.tsx`의 분기는 `isTauriRuntime()` 한 번뿐이다. 이후 열기·저장·드롭은 모두 같은 계약을 쓴다.
- 엔진은 런타임을 모른다 — `packages/*`는 한 줄도 바뀌지 않았다(A 소유 영역 무수정).
- Rust에 문서 처리 코드를 두지 않은 이유: 같은 동작을 두 언어로 구현하면 바이트 패리티를
  보장할 수 없다. Rust는 **경계**(창·권한·IPC)만 담당한다.

### 2.2 Vite `base` — 웹 배포와 WebView 자산 경로

Tauri는 `frontendDist`의 자산을 `tauri://localhost/` 루트에서 읽는다. 기존 `base: '/PKPilot0026/'`로는
자산을 찾지 못하므로, Tauri가 주입하는 `TAURI_ENV_PLATFORM`이 있을 때만 `base: './'`로 바꾼다.
GitHub Pages 배포는 환경 변수가 없으므로 종전과 동일하다 — 웹 배포 회귀 없음(E2E 108/108로 확인).

## 3. B501·B506 — Tauri 셸

| 항목 | 설정 |
| --- | --- |
| 창 | `label: main`, 1440×900, 최소 960×600, `dragDropEnabled: true` |
| 번들 | `active: true`, `targets: all` (Windows NSIS+MSI / macOS APP+DMG), 아이콘 5종 |
| CSP | `default-src 'self'; img-src 'self' asset: data: blob:; style-src 'self' 'unsafe-inline'; font-src 'self' data:; connect-src ipc: http://ipc.localhost` |
| 오프라인 | 외부 origin 불허 · `devUrl`은 개발 시에만 · 로컬 HTTP 서버 미사용 |
| Rust | `tauri 2` + `tauri-plugin-dialog 2` + `tauri-plugin-fs 2`, `build.rs` = `tauri_build::build()` |

## 4. B502·B503 — 네이티브 대화상자와 파일 권한

- 열기: `dialog.open({ multiple:false, filters: Office })` → `fs.readFile(path)` → 어댑터가 `Uint8Array`로 전달.
- 저장: `dialog.save({ defaultPath })` → `fs.writeFile(path, bytes)`. 취소하면 아무 파일도 만들지 않는다.
- 대화상자가 고른 경로는 Tauri가 **이번 실행 동안만** FS 스코프에 허용한다(`persisted-scope` 미사용).
- 정적 스코프는 사용자 문서 폴더 3곳으로 제한한다:

```json
{ "identifier": "fs:scope",
  "allow": [{ "path": "$DOCUMENT/**" }, { "path": "$DESKTOP/**" }, { "path": "$DOWNLOAD/**" }] }
```

- `$HOME/**`·전체 디스크 스코프는 열지 않았다. 테스트가 이 계약을 고정한다(`gate-b5.test.ts` §B502·B504).

## 5. B504 — 드래그 앤 드롭

데스크톱 WebView에서는 OS가 드롭을 가로채므로 DOM `drop` 이벤트에 파일이 오지 않는다.
그래서:

1. Rust가 `WindowEvent::DragDrop`을 받아 **Office 확장자(`xlsx`/`pptx`/`docx`) 경로만** FS 스코프에 넣는다.
2. JS는 `getCurrentWebview().onDragDropEvent`로 경로를 받아 `fs.readFile` → `openBytes`로 연다.
3. 웹은 기존 dropzone(DOM Drop) 그대로다 — `App.onDrop`은 데스크톱에서 조기 반환한다.

즉 드롭 하나가 "경로 허용 → 읽기 → 열기"로 이어지며, 권한은 **사용자가 직접 끌어다 놓은 파일**에만,
그 실행 동안만 열린다.

## 6. B509 — Web ↔ Desktop 파일 접근 패리티

### 6.1 테스트 (`tests/core/gate-b5.test.ts`, 11건)

| 검사 | 내용 |
| --- | --- |
| 어댑터 계약 | 웹: 선택→바이트, 저장→다운로드, digest=sha256 / 데스크톱: 대화상자 경로 읽기·쓰기 |
| 취소 | 웹 선택 취소 = null, 데스크톱 저장 취소 = 파일 미생성 |
| 드롭 | txt 무시, docx만 열기, 오류 리스너 미호출, 구독 해제 |
| 설정 계약 | `frontendDist`, 번들 active, 아이콘 존재, CSP(eval 없음·외부 origin 없음), 스코프 3곳 |
| **패리티** | 같은 픽스처를 웹(캡처)/데스크톱(실제 디스크)으로 열어 `runScenario` 4시나리오 실행 → `compareRunners` 차이 **0**, 저장 바이트 sha256 = `exportDigest` |

### 6.2 증거 하네스 (`qa:desktop-parity`)

`docs/engineering-b/wo-0005/tools/desktop-parity.mjs`는 같은 시나리오를 두 런타임에 올린다:

- 웹: Chromium 페이지(보안 컨텍스트 127.0.0.1)에서 `createWebFileAccess` + 다운로드 캡처
- 데스크톱: 이 OS의 실제 파일 시스템(`os.tmpdir()`)에서 `createDesktopFileAccess` + Node fs 브리지

로컬(Linux) 결과 — 4/4 `webSame=true`, `stored==export=true`:

| 포맷 · 시나리오 | exportDigest (앞 12자, Linux = Windows = macOS) |
| --- | --- |
| pptx-inspect-edit-transaction-export | `72393e4b3f2c…` |
| pptx-error-contract | `fadf6cc411ea…` |
| docx-inspect-edit-export | `79fb1291e654…` |
| docx-error-contract | `9b68a49caf86…` |

세 런타임(Linux·Windows NTFS·macOS APFS)에서 **exportDigest가 문자 단위로 같고**, 각 OS에서
어댑터를 통해 저장된 파일의 sha256도 `exportDigest`와 같다(`digestMatchesStored=true` 전건).
즉 데스크톱 파일 경로는 운영체제와 무관하게 같은 바이트를 남긴다.

CI에서는 ubuntu(웹+Node), windows-latest·macos-latest(Node 실제 FS)에서 같은 하네스를 돌려
OS별 파일 시스템 차이(경로 구분자·대소문자·유니코드 파일명)를 실측한다.

## 7. B507·B508 — Windows / macOS 패키징 (CI 실측)

워크플로 `.github/workflows/desktop.yml` (GitHub App `workflows` 권한 403 → 사용자 웹 세션 커밋).
실행 `Desktop (Tauri)` run **48871364239** (head `7b7d106`) — parity·windows·macos 3 job 전부 success.

| OS | 번들 | 결과 | 아티팩트 |
| --- | --- | --- | --- |
| windows-latest (x64) | `nsis,msi` | **PASS** | `HD2Lab Office_1.0.0_x64-setup.exe` 3,255,031 B (3.10 MiB) · `HD2Lab Office_1.0.0_x64_en-US.msi` 3,764,224 B (3.59 MiB) · 합계 7,019,255 B |
| macos-latest (arm64) | `app,dmg` | **PASS** | `HD2Lab Office.app` 5,703,418 B (5.44 MiB·내부 3파일) · `HD2Lab Office_1.0.0_aarch64.dmg` 3,608,152 B (3.44 MiB) · 합계 9,311,570 B |

증거 JSON은 `docs/engineering-b/wo-0005/evidence/desktop-artifacts-{windows,macos}.json`으로
아티팩트 업로드에 포함된다(크기·sha256).

### 7.1 macOS

- `macos-latest`(arm64)에서 `tauri build --bundles app,dmg` 성공(3분 51초 릴리스 프로파일).
- `.app`은 실행 바이너리·`Info.plist`·`icon.icns` 3파일 5.44 MiB, DMG 3.44 MiB.
- 서명·공증은 하지 않았다(§8) — 첫 실행 시 Gatekeeper 경고가 날 수 있다.
- `create-dmg` 도우미 산출물은 아티팩트 집계에서 제외했다.

## 8. NOT RUN — 실행하지 못한 항목 (허위 PASS 없음)

| 항목 | 상태 | 이유 |
| --- | --- | --- |
| GUI 실제 기동(창 표시) | **NOT RUN** | 컨테이너에 디스플레이·WebView 런타임이 없다. CI는 빌드까지만 수행 |
| 기동 시간·RAM·유휴 CPU | **NOT RUN** | 실기기 계측 필요 |
| 설치 관리자 실행→설치→첫 실행 | **NOT RUN** | Windows/macOS 실기기 필요 |
| 코드 서명·공증(notarization) | **NOT RUN** | 인증서 미보유. R2.0 배포 전 결정 필요 |
| Tauri WebView에서의 엔진 패리티 실행 | **NOT RUN** | A가 요청한 G10 증거 — WebView 안에서 하네스를 돌리려면 GUI 세션이 필요 |
| Linux 패키징(deb/AppImage) | 범위 외 | 이번 WO는 Windows/macOS |

## 9. 변경 파일

```
apps/workbench/src/lib/platform/{file-access.ts,tauri-bridge.ts,index.ts}   신규
apps/workbench/src/App.tsx                                                 열기·저장·드롭을 어댑터로
apps/workbench/vite.config.ts                                              Tauri base 분기
apps/workbench/src/components/{Header,StatusBar}.tsx                       WO-0005B 표기
apps/desktop/{package.json,README.md}                                      셸 패키지·문서
apps/desktop/src-tauri/{tauri.conf.json,Cargo.toml,build.rs,src/main.rs}    셸 실구현
apps/desktop/src-tauri/capabilities/default.json                           권한·스코프
apps/desktop/src-tauri/icons/*, icons-src/app-icon.png                     아이콘
tests/core/gate-b5.test.ts                                                 신규 11건
docs/engineering-b/wo-0005/{tools,evidence}/                               하네스·증거
.github/workflows/desktop.yml                                              CI(웹 세션 커밋)
package.json, package-lock.json                                            스크립트·의존성
```

## 10. 출시 후 발견·수정 — 파일 선택 취소 타임아웃

WO-0005B 첫 머지(`dc4533e`)의 웹 어댑터에는 **1,200ms 타임아웃으로 취소를 추정**하는 코드가
있었다. 사용자가 파일 선택기에서 1.2초 넘게 고민하면 `input.files`가 비어 있는 순간 취소로
판정되어, 그 뒤 고른 파일이 버려진다(PO QA `WO-QA-0001` F03 지적).

수정:

- 취소는 `input`의 **`cancel` 이벤트**로만 판정한다(Chromium 113+·WebKit 16.4+ 지원). 대화상자가
  아무리 오래 열려 있어도 선택을 버리지 않는다.
- `cancel`을 지원하지 않는 구형 엔진에서만 창 포커스 복귀 + 지연으로 대체 판정한다.
- `tests/e2e/wo-0005b-desktop-adapter.spec.ts`가 실제 파일 선택기 경로를 검증한다(3건). 그중
  선택을 2.2초 미루는 회귀 테스트가 이 결함을 고정한다.

F04(최소 권한)에 대한 답: 정적 스코프는 `$DOCUMENT/**`·`$DESKTOP/**`·`$DOWNLOAD/**` 세 폴더뿐이고,
그 밖의 경로는 대화상자가 그 실행 동안 허용한 것과 드롭한 파일로 제한된다. `$HOME/**`·루트 스코프는
쓰지 않는다(테스트가 고정). `persisted-scope`도 쓰지 않아 재시작하면 허용이 사라진다.

## 11. 남은 위험

1. **실기기 미검증** — GUI 기동·설치·첫 실행은 R1.0 배포 전 실기기에서 확인해야 한다.
2. **드래그 앤 드롭 단일 경로** — 데스크톱은 네이티브 드롭만 처리한다. OS가 드롭 이벤트를
   주지 않는 환경(일부 원격 데스크톱 세션)에서는 파일 열기 버튼을 써야 한다.
3. **저장 다이얼로그 반복** — 웹은 즉시 다운로드, 데스크톱은 매 내보내기마다 저장 위치를 묻는다
   (의도된 차이: 데스크톱은 파일을 남기지 않는다).
4. **코드 서명 부재** — SmartScreen/Gatekeeper 경고가 날 수 있다(R2.0).
