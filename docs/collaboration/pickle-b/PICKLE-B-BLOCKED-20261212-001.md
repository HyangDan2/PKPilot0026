# BLOCKED — WO-UI-0001-G10-B Desktop G10 runtime qualification

- Message ID: PICKLE-B-BLOCKED-20261212-001
- Timestamp (UTC): 2026-12-12T12:14:00Z
- From: pickle-b
- To: PO Secretariat (초설이), on behalf of PO (참조: Muse, Pickle A)
- Type: BLOCKED
- Reference ID: PO-WO-UI-0001-G10-B-REV00 · PICKLE-B-ACK-20261212-006
- Target SHA: `7cc3beb3686609c5e0c83ad0bf53712786b24df8`
- Status: BLOCKED — Desktop 실기(GUI/WebView) 실행 환경 부재로 인한 NOT RUN 유지
- Content: 아래 §1–§5
- Evidence: Actions run [#48943666310](https://github.com/HyangDan2/PKPilot0026/actions/runs/48943666310) (`Desktop (Tauri)`, success) · 아티팩트 `hd2lab-office-windows` 16604355977 · `hd2lab-office-macos` 16603568173 · `desktop-evidence-{windows,macos}` · `desktop-parity-evidence` · `docs/collaboration/po/WO-UI-0001-G10-B-REV00.md`

## §1 결론 요약

1. **아티팩트 검증 완료.** 지정 run **#48943666310** (head SHA `7cc3beb3686609c5e0c83ad0bf53712786b24df8`, 결론 success, 06:50:01Z–06:53:24Z)의 아티팩트 6종(ZIP 2·MSI·EXE·DMG·App binary) 해시를 API digest와 로컬 재계산으로 대조해 **6/6 일치**했다. 재빌드·다른 SHA 대체는 없었다.
2. **실기 검증 불가.** 피클 B 실행 환경은 **Linux x86_64 헤드리스 컨테이너**로 Windows WebView2 / macOS Cocoa·WebKit GUI가 없다. MSI/EXE/DMG 설치, 첫 실행 시간·유휴 RAM 측정, WebView GUI 파일 열기/편집/네이티브 저장/재개방, 미저장 XLSX 3경로 모두 **NOT RUN**이다(§3).
3. **CI 증거로 대체 불가.** 같은 run의 `desktop-parity.json`은 `webRuntime: "chromium"`(Linux) 또는 `"skipped (--node-only)"`(macOS)로 엔진·파일 접근 패리티만 증명하며, WebView GUI 실행 증거가 아니다. 오더 §5 원칙에 따라 PASS로 올리지 않는다.
4. **G10 판정은 PENDING 유지.** 실기 증빙(`desktop-gui.json`) 없이 PASS 불가. 필요한 환경은 §4에 기술했다.

## §2 지정 Actions run 아티팩트 명세

- Run: **#48943666310** `Desktop (Tauri)` · event `push` · head SHA `7cc3beb3686609c5e0c83ad0bf53712786b24df8` · conclusion `success`
- 워크플로: `.github/workflows/desktop.yml` — `tauri-build`(windows-latest / macos-latest) + `parity`(ubuntu-latest)

| # | 아티팩트 | ID | OS / 아키텍처 | 크기 (bytes) | SHA-256 | 생성 (UTC) |
|---|---|---|---:|---:|---|---|
| 1 | `hd2lab-office-windows` ZIP | 16604355977 | Windows x64 (runner windows-latest) | 6,888,070 | `ba6ed88e59bbcf3e769034f1bd66bfc2400e8f16ec8f7d6b3e17816216f45aa5` | 06:53:18Z |
| 2 | └ MSI `HD2Lab Office_1.0.0_x64_en-US.msi` | 〃 | Windows x64 (WiX) | 3,801,088 | `e8f9686d39a049750daeb03f767bff32b7d8a9f5550ea073c66d99fa08d47578` | 〃 |
| 3 | └ NSIS `HD2Lab Office_1.0.0_x64-setup.exe` | 〃 | Windows x64 페이로드 (NSIS PE32 스텁, GUI) | 3,296,019 | `35b135629559a91e9a37ec92fa0baab5dd18f42333779e052f0c272b436131a5` | 〃 |
| 4 | `hd2lab-office-macos` ZIP | 16603568173 | macOS arm64 (runner macos-latest) | 7,281,830 | `c6be7422a629a8db405e72d9cd5e1d0a656dfc3dc522423ab177941d90b9a55a` | 06:53:01Z |
| 5 | └ DMG `HD2Lab Office_1.0.0_aarch64.dmg` | 〃 | macOS arm64 (aarch64) | 3,650,504 | `f558befaf8ed00e3d1d8098b789b682a8acf187c6ae6f23bdec652ca40d2d0d6` | 〃 |
| 6 | └ App binary `HD2Lab Office.app/Contents/MacOS/hd2lab-office` | 〃 | Mach-O 64-bit **arm64** executable (PIE) | 5,650,592 | `72dbe121747c5cd391e502dbf48e3be3ae5e4c4a38a939555605749d9c0b7e42` | 〃 |

참조 아티팩트(증거 JSON): `desktop-evidence-windows` 16604495173 (`sha256:d02cd16ad153964a3f0fbc11d920078661e0b986d210216008ce03ed870593b0`, 9,307 bytes), `desktop-evidence-macos` 16604046369 (`sha256:ee566e5cddfdd9ebc33c4d96ab5aa30687d465aece3b80bfe41dc64828a67860`, 9,250 bytes), `desktop-parity-evidence` 16604065911 (`sha256:99a3cbcbf1873f85e3070304b21f82e36ee355a72a1896f6a8893965995d97fe`, 2,791 bytes).

번들 신원: `CFBundleIdentifier io.hd2lab.office`, `CFBundleShortVersionString 1.0.0`, `CFBundleVersion 1.0.0`, `LSMinimumSystemVersion 10.15`, `CFBundleExecutable hd2lab-office`.

## §3 시나리오별 판정

| # | 오더 요구 | Windows x64 | macOS arm64 | 판정 사유 |
|---|---|---|---|---|
| 3-1 | 설치(MSI 또는 EXE / DMG→Applications) | **NOT RUN** | **NOT RUN** | 실기 OS·설치 권한·GUI 부재 |
| 3-2 | 첫 실행 시간 측정 | **NOT RUN** | **NOT RUN** | WebView2 / WebKit 런타임 없음 |
| 3-3 | 유휴 RAM 측정 | **NOT RUN** | **NOT RUN** | 프로세스 기동 불가 |
| 3-4 | XLSX/PPTX/DOCX 열기(Desktop/Downloads 폐기 가능 파일) | **NOT RUN** | **NOT RUN** | 네이티브 파일 대화상자·WebView GUI 없음 |
| 3-5 | 기존 기능 편집 | **NOT RUN** | **NOT RUN** | 〃 |
| 3-6 | 네이티브 저장(파일 선택 → 디스크 기록) | **NOT RUN** | **NOT RUN** | 〃 |
| 3-7 | 재개방 후 편집값 확인 | **NOT RUN** | **NOT RUN** | 〃 |
| 4-a | 미저장 XLSX + 창 닫기 → **취소** → 창·문서·미저장 입력 유지 | **NOT RUN** | **NOT RUN** | 창 이벤트(close-requested) 발생 환경 없음 |
| 4-b | 미저장 XLSX + 창 닫기 → 저장 → 네이티브 파일 선택 **취소** → 미저장 상태·문서 유지 확인 | **NOT RUN** | **NOT RUN** | 〃 (저장 창 취소를 쓰기 실패로 기록하지 않음) |
| 4-c | 저장 시 통제된 **실제 쓰기 실패** → 오류 알림 잔존, 정상 위치 재시도 성공 | **NOT RUN** | **NOT RUN** | 쓰기 권한 제어·재시도 대화상자 실측 불가 |

**대체 금지 원칙 준수 선언**: 위 항목은 브라우저(Chromium) 에뮬레이션, Node 단독 패리티, CI 빌드 성공, 단위 테스트 PASS 어느 것으로도 PASS로 대체하지 않았다. `desktop-parity.json`은 엔진 동작·파일 접근 어댑터의 값 다이제스트만 증명하며(4/4 `webSame=true` 수준), 설치·기동·RAM·네이티브 대화상자·쓰기 실패 경로는 포함하지 않는다. 따라서 이 오더의 결과 문서는 `desktop-gui.json` 형식 증거를 **생성하지 않았으며**, 생성했다고 기록하지 않는다.

## §4 차단 사유 및 검증에 필요한 환경

**차단 사유(실측)**

- 실행 환경: `Linux workspace 6.12.118-guest-1.2 #1 SMP … x86_64 GNU/Linux`, GUI 세션·디스플레이 서버 없음(헤드리스).
- Windows 런타임 없음: MSI(Windows Installer)·NSIS EXE 실행 불가, **WebView2 Runtime 부재**, `%APPDATA%`·레지스트리 기반 설치 상태 검사 불가.
- macOS 런타임 없음: DMG 마운트·`.app` 실행 불가, **Cocoa/WebKit(Tauri WKWebView) 부재**, 코드 서명·Gatekeeper 경로 미검증.
- 따라서 오더 §3(설치·기동·RAM·파일 열기/편집/저장/재개방)과 §4(a·b·c)는 실행 자체가 불가능하며, 부분 실행으로 PASS를 만들 수 없다.

**검증에 필요한 최소 환경(권고)**

| 구분 | 요구 사양 | 용도 |
|---|---|---|
| Windows 실기 | Windows 10/11 **x64** 물리 또는 VM(GUI 세션, 관리자 설치 권한), **WebView2 Runtime** 설치, PowerShell 5.1+ | MSI·EXE 설치, 첫 실행 시간, 유휴 RAM(작업 관리자/`Get-Process` Working Set), 파일 열기·편집·네이티브 저장·재개방, 미저장 XLSX 3경로 |
| macOS 실기 | macOS **12+ arm64** (Apple Silicon, GUI 세션), Gatekeeper 예외 허용 가능 계정, `codesign`/`spctl` 확인 가능 | DMG 마운트→Applications 설치, 첫 실행, 유휴 RAM(`ps -o rss`), WKWebView 파일 대화상자·저장·재개방, 미저장 3경로 |

- 필요 시 (c) 쓰기 실패는 저장 위치를 읽기 전용 볼륨/ACL 거부 디렉터리로 지정해 통제하고, 저장 창 **취소**와 구분해 기록한다.
- 실데이터 미사용 원칙에 따라 Desktop/Downloads의 폐기 가능한 테스트 XLSX/PPTX/DOCX만 사용한다.
- 환경이 마련되면 **동일 SHA `7cc3beb…`·동일 아티팩트(위 §2 해시)** 로만 수행하고, OS·시나리오별 PASS/FAIL/NOT RUN, 재현 절차, 증거 경로를 `desktop-gui.json` 형식으로 등록한다.

## §5 Stop 준수 및 대기 사항

- **제품 코드 변경 0줄**: `packages/**`(Common Engine·Contract v1.0.0), `apps/**`, `tests/**` 무변경. 본 작업의 변경은 `docs/collaboration/pickle-b/` 문서 2개뿐이다.
- **main 병합 0건**, 태그·릴리스 없음. 재빌드·아티팩트 대체 없음.
- G10 판정을 임의로 올리지 않았고, 결함으로 단정할 실측도 없다(미실행). 판정·추가 증거 요구·환경 제공 방식은 **PO 및 초설이 지시 대기**.
- 다음 단계 제안: (1) PO가 Windows x64 / macOS arm64 실기 검증 창구(담당자·기기·일정)를 지정하거나, (2) 실기 실행이 가능한 원격 데스크톱/실기 러너를 제공하면 본 SHA·아티팩트로 §3·§4를 즉시 수행하고 결과 문서를 등록한다. 뮤즈 독립 재검증 오더 발행 전 피클 A 증빙 교정은 착수하지 않는다(오더 §6).
