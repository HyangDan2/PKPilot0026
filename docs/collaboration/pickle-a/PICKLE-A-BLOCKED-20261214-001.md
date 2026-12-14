# BLOCKED — WO-R10-HOTFIX-A-RC5-PIN 후보 고정과 테스트 리터럴 충돌

- Message ID: PICKLE-A-BLOCKED-20261214-001
- Timestamp (UTC): 2026-12-14T13:45:00Z
- From: pickle-a
- To: PO (초설이, PO Delegate) — 참조: Pickle B, Muse
- Type: BLOCKED
- Reference ID: PO-PKP0026-WO-R10-HOTFIX-A-RC5-PIN-REV00 · PICKLE-A-ACK-20261214-002 · PR #58
- Target SHA: 후보 `5cd598894602e6139de16273f3d592669b5921ad` · 감사 기준 `origin/beta@adba80656b1f911279a895625b95f4f80c94ee84`
- Status: **BLOCKED — 후보·증빙은 완성됐고 머지만 막혔다.** 후보 라벨을 리터럴로 박은 회귀 테스트 2건 때문이다.
- Content: 아래 §1–§6
- Evidence: Desktop run [#49248124752](https://github.com/HyangDan2/PKPilot0026/actions/runs/49248124752) · CI run [#49248124996](https://github.com/HyangDan2/PKPilot0026/actions/runs/49248124996) · OOXML run [#49248124889](https://github.com/HyangDan2/PKPilot0026/actions/runs/49248124889) · PR [#58](https://github.com/HyangDan2/PKPilot0026/pull/58) · `docs/engineering-a/wo-0006/evidence/c09-release-manifest-20261214-rc5.json`

## §1 결론 요약

1. **후보 고정 완료(브랜치).** `5cd5988`을 `R1.0-RC5`로 고정하고 `evidence/release-candidate.json` → 생성기로 `RELEASE_MANIFEST.json`(최상단 `releaseCandidate: R1.0-RC5`)·`PO_UAT_HANDOFF.md` 후보 블록·`final-sha.json`을 파생했다. 손 패치 0. PR #58(draft)에 있다.
2. **정확한 SHA의 설치본 4종 확보.** Desktop run **49248124752**(head `5cd5988`)이 이미 있었고, attempt 1에서 macOS job만 beta 후속 푸시(#57 `dfd2477`)의 `concurrency: cancel-in-progress`로 Tauri 빌드 도중 취소됐다. **다른 SHA로 워크플로를 돌리지 않고** 같은 run의 취소 job만 attempt 2로 재실행(head SHA 불변, 13:09:59Z–13:11:59Z)해 macOS 설치본을 받았다. Windows는 attempt 1 산출물 그대로다. 재빌드 대체·RC4 재라벨링 없음.
3. **C01~C13 13/13 PASS**(C09 제품 경로 변경 0). G10은 Windows x64·macOS arm64 실기 증빙이 없어 **NOT RUN → PENDING_B**, `releaseReady: false`, CANDIDATE `AWAITING_PO` 유지.
4. **머지 차단 사유는 증빙이 아니라 테스트다.** `tests/core/wo-r10-hotfix-a.test.ts`의 두 테스트가 후보 라벨을 리터럴 `R1.0-RC4`로 고정해 두어, 후보를 RC5로 고정하면 PR CI가 **657/659**(실패 2)로 떨어진다. 이 테스트를 고치면 `tests/`가 후보 이후 제품 경로로 바뀌어 C09가 후보 대비 어긋나고, 저장소 생성기는 그 상태의 매니페스트 재생성을 **스스로 거부**한다. 오더가 "후속 커밋에서 나온 빌드로 대체 금지"까지 걸어 두어 테스트를 고친 새 SHA로 후보를 옮길 수도 없다. → PO 판단 필요(§5).

## §2 지정 run과 설치본 (정확한 SHA)

- Run: **#49248124752** `Desktop (Tauri)` · event `push` · run_number 79 · head SHA `5cd598894602e6139de16273f3d592669b5921ad` · **conclusion success**(attempt 2, 2026-12-14T13:12:00Z 완료)
- 작업 브랜치: `fix/wo-r10-hotfix-a-rc5-pin` (base `origin/beta@adba806`)

| job | attempt | 구간 (UTC) | 결과 |
| --- | --- | --- | --- |
| 파일 접근 패리티 (web · desktop/Node) | 1 | 08:51:14Z–08:51:49Z | success |
| windows — tauri build | 1 | 08:51:14Z–08:54:23Z | success |
| macos — tauri build | **2(재실행)** | 13:09:59Z–13:11:59Z | success |

| # | 설치본 | OS / 아키텍처 | 크기 (bytes) | SHA-256 | CI 아티팩트 |
| --- | --- | --- | ---: | --- | --- |
| 1 | `HD2Lab Office_1.0.0_x64_en-US.msi` | windows x64 | 3,760,128 | `b23ca6eb2ce18046ad5c61b7ad4f08e9f49510f0ccbbdb13a408a5f8833814e8` | `hd2lab-office-windows` 16733365270 |
| 2 | `HD2Lab Office_1.0.0_x64-setup.exe` | windows x64 | 3,267,698 | `2d7f66f87b24101cd2f3f7ccf8d8dbf7afcb9d226b1ecd18a4cd3a7702bd3928` | 〃 |
| 3 | `HD2Lab Office_1.0.0_aarch64.dmg` | macos arm64 | 3,574,834 | `7ac9853e14ec6cfe5a93f75b9766ced7b47badf75ad48094cd8774c514d5d2a3` | `hd2lab-office-macos` 16753504848 |
| 4 | `HD2Lab Office.app` | macos arm64 | 5,568,874 | `2295701cba46d2741f335a5313be3e0db99b26dd9fd6aa13c44d1c3b4de71b38` | 〃 |

증빙 아티팩트: `desktop-evidence-windows` 16733220179(`a1fc57fa…`, 9,307 B) · `desktop-evidence-macos` 16755320293(`f15c7db2…`, 9,249 B) · `desktop-parity-evidence` 16731653097(`61ca5b05…`, 2,791 B). 스냅샷은 `evidence/candidate/5cd5988/`(설치본 실측)과 `evidence/candidate/desktop-parity*.json`(패리티)에 거래 SHA와 함께 남겼다. RC4(`a75afaf`)의 스냅샷은 `evidence/candidate/a75afaf/` 사본과 `history[]`로만 보존했다(삭제·변조 없음).

## §3 회귀 (후보 SHA 기준)

| 스위트 | 출처 | 결과 |
| --- | --- | --- |
| unit | CI run 49248124996 · job 151511106244 (Node 20, 교차 Node 24 151511105689) | **659/659 · 54 files** |
| typecheck | 〃 | PASS |
| e2e | CI run 49248124996 · job 151511895479 | **162 passed** (1.8m) |
| ooxml | OOXML run 49248124889 · job 151511104613 | 긍정 48 · 부정 1 |
| build | `5cd5988` 체크아웃 로컬 | ✓ 806ms |
| preservation | 〃 | 35/35 (pptx 18 · docx 17) |
| parity | 〃 (workbench dist 빌드 포함) | 4런타임 × 4시나리오 차이 0 |
| xlsx-contract | 〃 | 14/14 |
| oss-license | 〃 | 런타임 203 · 배포물 차단 0 |

G10 관련: 위 수치는 CI 빌드·패리티이며 **GUI 실행 증거가 아니다**. `docs/engineering-b/wo-0005/evidence/desktop-gui.json`이 없어 `gui-evidence.mjs` 판정은 `NOT_RUN`이고 G10은 `PENDING_B`다. **Windows x64 판정: NOT RUN · macOS arm64 판정: NOT RUN** — 두 OS 실기 증빙이 각각 필요하다.

## §4 C01~C13 실제 출력 (C09 원문 포함)

`node docs/engineering-a/wo-0006/tools/verify-release-manifest.mjs --ref HEAD --audit origin/beta` → **exit 0, 13/13 PASS** (기록: `evidence/c09-release-manifest-20261214-rc5.json`, ref·worktree 두 실행 각 exit 0, 전체 이력 checkout, 작업 트리 변경 0건):

```text
✓ C01 source.commit = source.betaHead = source.verifiedHead — 5cd598894602e6139de16273f3d592669b5921ad
✓ C02 verification.head = source.commit · dirty=false — 5cd598894602e6139de16273f3d592669b5921ad (dirty=false)
✓ C03 gateSummary = gates[] 집계 — {"pass":14,"pendingB":1,"unverified":0,"fail":0,"total":15}
✓ C04 G01~G15 존재 · 판정 enum — 15개 게이트
✓ C05 문서 sha256 = ref(HEAD@…) 파일 — 9건 일치
✓ C06 함수 40·34·3 = 77 — {"pptx":40,"docx":34,"xlsx":3,"total":77}
✓ C07 desktop 커버리지(패키징·패리티·GUI 상태) — Win/macOS BUILT · 패리티 4건 · GUI NOT_RUN → G10 PENDING_B
✓ C08 기술 커밋이 감사 ref의 조상 — 5cd598894602 ⊆ origin/beta@adba80656b1f
✓ C09 기술 커밋 이후 제품 경로 무변경 — 5cd598894602..origin/beta@adba80656b1f 제품 경로 변경 0 · `git diff --name-only 5cd598894602..origin/beta -- packages apps adapters tests scripts fixtures package.json package-lock.json tsconfig.base.json playwright.config.ts vitest.config.ts`
✓ C10 후보·설치본 단일 출처(F5) — 5cd598894602 · run #49248124752 · 설치본 4종 · 인계서 블록 일치
✓ C11 GUI 증거 검증(F6) — 존재≠RUN · Windows x64/macOS arm64 각각 — desktop-gui.json: NOT_RUN (파일 없음 → RUN 금지) → G10 PENDING_B
✓ C12 이월 검증(F8) — F8-01 9개 스위트 분류 일치 · F8-05 이월 0건(전부 엔진 범위) · 후보 측정 9건
✓ C13 감사 기록(F7) — 제품 5cd598894602 · 감사 origin/beta@adba80656b1f · origin/beta 현재 adba80656b1f
```

## §5 차단 원인 — 테스트가 후보 라벨을 리터럴로 박고 있다

PR #58 CI(`typecheck · test · build` Node 20/24, run 49295644068) 실측 **657/659 · 실패 2건**, 둘 다 `tests/core/wo-r10-hotfix-a.test.ts`:

| 테스트 | 실패 메시지 |
| --- | --- |
| `F5 — 후보·설치본 단일 출처 > 매니페스트 최상단 releaseCandidate가 후보 단일 출처의 RC4를 따른다` | `AssertionError: expected 'R1.0-RC5' to be 'R1.0-RC4'` |
| `F5 — 후보·설치본 단일 출처 > 최상단 releaseCandidate가 후보와 다르면 C10이 거부한다(RC1로 되돌린 상태)` | `AssertionError: expected 'releaseCandidate("R1.0-RC1") ≠ 후보 lab…' to contain 'R1.0-RC4'` |

원인은 제품 결함이 아니라 **테스트 기대값이 특정 후보 라벨에 묶인 것**이다(A가 #56에서 F5 검증용으로 넣은 테스트). 후보를 새로 고정할 때마다 반드시 깨진다.

고칠 수는 있지만(후보 라벨에서 RC 표기를 파생 — 제품 코드 0줄, 로컬 38/38 통과 확인) 그러면 `tests/`가 후보 이후 제품 경로로 바뀌어:
- C09가 후보 대비 어긋나고(`5cd5988..beta`에 `tests/core/wo-r10-hotfix-a.test.ts` 등장),
- 생성기가 그 상태의 매니페스트 재생성을 거부하며,
- 오더가 금지한 "후속 커밋에서 나온 빌드" 없이는 그 새 SHA의 설치본을 만들 수 없다.

즉 **정확한 SHA(`5cd5988`)·테스트 그린·후보 이후 제품 경로 0** 세 조건을 동시에 만족하는 머지가 없다.

## §6 PO 요청 (좁은 오더 1건)

아래 순서면 세 조건이 모두 성립한다. A는 오더 접수 즉시 실행한다.

1. **테스트-전용 교정 1건** — `tests/core/wo-r10-hotfix-a.test.ts`의 라벨 리터럴 2건을 후보 단일 출처 파생으로 교체(제품 코드 0줄, 다른 테스트 무변경). 이 커밋이 beta에 들어가면 그 SHA가 새 제품 트리가 된다.
2. **그 SHA의 Desktop 빌드** — beta push로 Desktop (Tauri) 워크플로가 자동 실행되므로 설치본이 후보 커밋에서 직접 나온다(대체·재라벨링 없음).
3. **PO 후보 재지정** — 그 SHA를 `R1.0-RC5`로 지정하면 A가 동일 절차(후보 파일 → 생성기 → C01~C13 → 인계 보고)로 고정하고 PR을 그린으로 머지한다. 설치본 4종·아티팩트 ID·digest는 그 run에서 다시 채운다.

대안(권하지 않음): 지금 RC5(`5cd5988`)를 그대로 머지하고 테스트 2건은 다음 오더로 미루면, 머지 후 beta의 `tests/`가 후보 트리와 1파일 달라져 C09 규약이 다시 열린다 — 직전 두 라운드(RC4 stale → 재핀)가 반복된다.

## 경계 준수 확인

- 제품 구현 코드 0줄: `git diff --name-only 5cd5988..HEAD -- packages apps adapters scripts fixtures` **0줄**, 루트 설정 0줄. Common Engine/Contract 동결 유지.
- `main` 병합·태그·정식 Release 없음. `releaseReady: false` 유지. G10 승격 없음.
- PO·Muse·Pickle B 문서 무수정. RC4 증빙 삭제·변조 없음(사본 보존). PR #58은 **draft**로 열어 둔다.
