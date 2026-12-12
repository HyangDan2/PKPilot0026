# PO UAT 인계서 — R1.0 RC (PKPilot0026 Office Standalone)

- 작성: pickle-a (WO-UI-0001-G10-A REV.00 §4)
- 작성 시각 (UTC): 2026-12-12T13:45:00Z
- 후보 커밋: `7cc3beb3686609c5e0c83ad0bf53712786b24df8` — PR [#46](https://github.com/HyangDan2/PKPilot0026/pull/46) 스쿼시 머지(2026-12-12T06:49:58Z, `beta`)
- 지정 설치본: [Desktop (Tauri) run #48943666310](https://github.com/HyangDan2/PKPilot0026/actions/runs/48943666310) — head SHA `7cc3beb`, 결론 success (06:50:01Z–06:53:24Z)
- 릴리스 상태: **HOLD — `releaseReady: false`** (`RELEASE_MANIFEST.json`). G10은 `PENDING_B`/NOT RUN이며, 이 인계서의 표를 PO가 채우기 전에는 릴리스가 아니다.
- 증빙 출처 대장: `docs/engineering-a/wo-0006/evidence/evidence-provenance.json`

이 문서는 **실행 기록이 아니라 인계 양식**이다. A가 측정하지 않은 항목은 `NOT RUN`으로 두고, PO UAT에서 채워 넣는다. 실행하지 않은 항목을 PASS로 적지 않는다.

## 1. 대상 환경

| 구분 | 대상 | 요구 사양 |
| --- | --- | --- |
| Windows | **Windows x64** (10/11, GUI 세션, 관리자 설치 권한) | WebView2 Runtime, PowerShell 5.1+ |
| macOS | **macOS arm64** (Apple Silicon, 12+, GUI 세션) | Gatekeeper 예외 허용 가능 계정, `codesign`/`spctl` 확인 가능 |
| 데이터 | Desktop/Downloads의 **폐기 가능한** 테스트 XLSX/PPTX/DOCX만 | 실데이터 사용 금지 |

## 2. 지정 설치본과 검증된 해시

run #48943666310의 아티팩트 6종. 해시는 `PICKLE-B-BLOCKED-20261212-001.md` §2의 표와 **6/6 일치**하며, A가 이번 작업에서 GitHub API digest(ZIP 2종)와 내려받은 파일의 로컬 `sha256sum`(MSI·EXE·DMG·App binary)으로 다시 대조했다.

| # | 아티팩트 | ID | OS / 아키텍처 | 크기 (bytes) | SHA-256 | 확인 방법 |
| --- | --- | --- | --- | ---: | --- | --- |
| 1 | `hd2lab-office-windows` ZIP | 16604355977 | Windows x64 | 6,888,070 | `ba6ed88e59bbcf3e769034f1bd66bfc2400e8f16ec8f7d6b3e17816216f45aa5` | GitHub API digest |
| 2 | └ `HD2Lab Office_1.0.0_x64_en-US.msi` | 〃 | Windows x64 (WiX) | 3,801,088 | `e8f9686d39a049750daeb03f767bff32b7d8a9f5550ea073c66d99fa08d47578` | 로컬 재계산 |
| 3 | └ `HD2Lab Office_1.0.0_x64-setup.exe` | 〃 | Windows x64 (NSIS PE32 GUI 스텁) | 3,296,019 | `35b135629559a91e9a37ec92fa0baab5dd18f42333779e052f0c272b436131a5` | 로컬 재계산 |
| 4 | `hd2lab-office-macos` ZIP | 16603568173 | macOS arm64 | 7,281,830 | `c6be7422a629a8db405e72d9cd5e1d0a656dfc3dc522423ab177941d90b9a55a` | GitHub API digest |
| 5 | └ `HD2Lab Office_1.0.0_aarch64.dmg` | 〃 | macOS arm64 | 3,650,504 | `f558befaf8ed00e3d1d8098b789b682a8acf187c6ae6f23bdec652ca40d2d0d6` | 로컬 재계산 |
| 6 | └ `HD2Lab Office.app/Contents/MacOS/hd2lab-office` | 〃 | Mach-O 64-bit arm64 (PIE) | 5,650,592 | `72dbe121747c5cd391e502dbf48e3be3ae5e4c4a38a939555605749d9c0b7e42` | 로컬 재계산 |

- 재빌드·다른 SHA 아티팩트로 대체하지 않는다. 위 6종이 이 후보의 설치본이다.
- 참조 증거 아티팩트: `desktop-evidence-windows` 16604495173 (`sha256:d02cd16ad153964a3f0fbc11d920078661e0b986d210216008ce03ed870593b0`), `desktop-evidence-macos` 16604046369 (`sha256:ee566e5cddfdd9ebc33c4d96ab5aa30687d465aece3b80bfe41dc64828a67860`), `desktop-parity-evidence` 16604065911 (`sha256:99a3cbcbf1873f85e3070304b21f82e36ee355a72a1896f6a8893965995d97fe`).
- 번들 신원: `CFBundleIdentifier io.hd2lab.office` · `CFBundleShortVersionString 1.0.0` · `LSMinimumSystemVersion 10.15`.

## 3. 3형식 열기 → 편집 → 저장 → 재개방

각 형식마다 한 번씩. 기대 결과는 "재개방 후에도 편집값이 남아 있고, 저장 파일이 다시 열린다"이다.

| # | 형식 | 절차 | 기대 결과 | Windows x64 | macOS arm64 |
| --- | --- | --- | --- | :---: | :---: |
| 3-1 | 설치 | MSI(또는 NSIS EXE) 설치 / DMG → Applications | 설치 완료, 앱 실행 가능 | **NOT RUN** | **NOT RUN** |
| 3-2 | 첫 실행 | 앱 첫 기동 | 기동 성공, 첫 화면 표시 (시간 기록) | **NOT RUN** | **NOT RUN** |
| 3-3 | XLSX | 열기 → 셀 값·수식 편집 → 저장(네이티브 대화상자) → 앱에서 재개방 | 편집값 유지, 파일이 정상 열림 | **NOT RUN** | **NOT RUN** |
| 3-4 | PPTX | 열기 → 텍스트 편집 → 저장 → 재개방 | 편집값 유지 | **NOT RUN** | **NOT RUN** |
| 3-5 | DOCX | 열기 → 문단 편집 → 저장 → 재개방 | 편집값 유지 | **NOT RUN** | **NOT RUN** |
| 3-6 | 웹↔데스크톱 일치 | 같은 파일을 웹 워크벤치와 데스크톱에서 각각 열고 저장 결과 비교 | 편집 결과·보존 동작 동일 | **NOT RUN** | **NOT RUN** |

## 4. 미저장 XLSX 세 경로 (별개 항목)

세 경로를 **서로 다른 항목으로** 기록한다. 특히 (b) 저장 창 취소를 (c) 쓰기 실패로 적지 않는다.

| # | 절차 | 기대 결과 | Windows x64 | macOS arm64 |
| --- | --- | --- | :---: | :---: |
| 4-a | 미저장 편집 후 **창 닫기 → 취소** | 창·문서·미저장 입력이 그대로 유지 | **NOT RUN** | **NOT RUN** |
| 4-b | 미저장 편집 후 창 닫기 → **저장** → 네이티브 파일 선택 **취소** | 창·문서·미저장 상태 유지 (쓰기 실패로 기록 금지) | **NOT RUN** | **NOT RUN** |
| 4-c | 저장 위치를 읽기 전용 볼륨/ACL 거부 디렉터리로 지정해 **실제 쓰기 실패** → 정상 위치로 재시도 | 오류 알림이 사라지지 않고 남음, 재시도 성공 | **NOT RUN** | **NOT RUN** |

## 5. 실행 시간·RAM (미실행)

| 측정 | Windows x64 | macOS arm64 | 측정 방법 |
| --- | :---: | :---: | --- |
| 첫 실행 시간(설치 직후 콜드 스타트) | **NOT RUN** | **NOT RUN** | 스톱워치/이벤트 로그, 3회 평균 |
| 유휴 RAM | **NOT RUN** | **NOT RUN** | Windows `Get-Process` Working Set · macOS `ps -o rss` |
| 파일 열기 소요(1MB·10MB급) | **NOT RUN** | **NOT RUN** | 앱 표시 시간, 3회 평균 |

## 6. NOT RUN 목록 (PASS로 승격하지 않음)

- 위 §3~§5의 **전 항목** — A·B 모두 Windows/macOS GUI 세션이 없어 실행하지 못했다(피클 B 환경: Linux x86_64 헤드리스, `PICKLE-B-BLOCKED-20261212-001` §4).
- 코드 서명·공증(Gatekeeper/스마트스크린) — 확인하지 않았다.
- 실제 iOS/Android 물리 기기, 브라우저 에뮬레이션 결과는 데스크톱 실기 증거가 아니다.
- CI의 `desktop-parity.json`은 `webRuntime: chromium`(Linux)/`skipped (--node-only)`(macOS)으로 엔진·파일 접근 패리티만 증명하며 WebView GUI 실행 증거가 아니다.

## 7. 기록 양식 (PO가 채우는 표)

| 항목 | 결과 (PASS / FAIL / NOT RUN) | 증거 경로·메모 |
| --- | --- | --- |
| 3-1 설치 (Win) | | |
| 3-1 설치 (mac) | | |
| 3-2 첫 실행 (Win) | | |
| 3-2 첫 실행 (mac) | | |
| 3-3 XLSX 왕복 (Win) | | |
| 3-3 XLSX 왕복 (mac) | | |
| 3-4 PPTX 왕복 (Win) | | |
| 3-4 PPTX 왕복 (mac) | | |
| 3-5 DOCX 왕복 (Win) | | |
| 3-5 DOCX 왕복 (mac) | | |
| 4-a 창 닫기 취소 (Win / mac) | | |
| 4-b 저장창 취소 (Win / mac) | | |
| 4-c 실제 쓰기 실패·재시도 (Win / mac) | | |
| 5 첫 실행 시간·유휴 RAM (Win / mac) | | |

결과는 `docs/engineering-b/wo-0005/evidence/desktop-gui.json` 형식(OS·시나리오별 판정·재현 절차·증거 경로)으로 등록하면 매니페스트 생성기가 `desktop.guiExecution`을 `RUN`으로 읽는다. **그때만** G10 판정을 올릴 수 있다(`tests/core/gate-a6.test.ts`가 이 연결을 조인다).

## 8. 함께 인계하는 것 (웹 워크벤치)

- 정적 워크벤치: https://hyangdan2.github.io/PKPilot0026/ (후보 커밋 `7cc3beb` 기준 빌드 `workbench-dist` 2,215,963 B, Deploy run 48943666398 success)
- 웹에서 이미 확인된 것: 일반/개발자 모드 분리, 1440 접힘 시 문서 폭 93.6%, 390 툴바 2줄, 3형식 새 문서, 맞춤·줌, 대비비 AA, Playwright 145/145(Muse 독립 판정 `MUSE-QA-PASS-20261212-005`).
- 웹에서도 NOT RUN: 실제 Tauri 창 닫기 훅, 네이티브 저장 대화상자, 물리 기기.

## 9. 근거

- 오더: `docs/collaboration/po/WO-UI-0001-G10-A-REV00.md` · `WO-UI-0001-G10-B-REV00.md`
- B 차단 보고·해시 표: `docs/collaboration/pickle-b/PICKLE-B-BLOCKED-20261212-001.md`
- Muse 통합 판정: `docs/collaboration/muse/MUSE-QA-PASS-20261212-005.md`
- A 완료 보고: `docs/collaboration/pickle-a/PICKLE-A-FIX-20261212-002.md`
- 매니페스트·검증: `docs/release/RELEASE_MANIFEST.json` · `npm run qa:release-manifest` (C01~C09)
