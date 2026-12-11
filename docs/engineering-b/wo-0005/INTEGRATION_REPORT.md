# WO-0005B — INTEGRATION REPORT

**PKPilot0026 — Office Standalone R1.0** · Pickle B
작성 2026-12-12 · 착수 `beta` **`13ec086`** · A의 `29541ed`(G04 PASS·RELEASE_MANIFEST) 병합 · 최종 `beta` **`dc4533e`**

## 1. 통합 결과

| 항목 | 값 |
| --- | --- |
| 작업 브랜치 | `feat/wo-0005-b` (머지 후 삭제) |
| PR | **#34** `https://github.com/HyangDan2/PKPilot0026/pull/34` |
| 스쿼시 머지 | **`dc4533e`** (2026-12-11T20:50:31Z) |
| 시작 기준 | `beta 13ec086` |
| 통합 전 `beta` | `29541ed` — A의 G04 PASS 승격(PR #35)·릴리스 문서(PR #36) |
| 충돌 | **없음** (자동 병합). `docs/release/*`·`tests/core/gate-a6.test.ts`는 A 변경 그대로 |
| `main` | **변경 없음** |
| A 소유 파일 diff | **0줄** (`packages/contracts|core|opc|pptx|docx`, `apps/cli`, `adapters/mcp|node`) |

## 2. 병합 전 검증 (PR #34, head `e251559`)

| 워크플로 | 런 | 결과 |
| --- | --- | --- |
| `CI` (Node 20·24 typecheck·test·build + Playwright smoke) | 48872209870 | **success** |
| `OOXML Schema Oracle` | 48872209921 | **success** |
| `Desktop (Tauri)` — 패리티(ubuntu) · windows-latest · macos-latest | 48872209969 | **success** |

데스크톱 빌드 실측은 이 런의 아티팩트에서 나왔다(HEAD `7b7d106`, run **48871364239**에서 최초 green).

로컬 재검증(통합 후 `beta 29541ed` 병합 상태):

```
typecheck   PASS
vitest      538/538 (48 files)
e2e         108/108 (9 files)
qa:ooxml    긍정 48 + 부정 1 PASS
build       PASS
qa:desktop-parity  4/4 webSame=true
```

## 3. 병합 후 `beta` 확인

| 항목 | 결과 |
| --- | --- |
| `beta` HEAD | **`dc4533e`** |
| `CI` (push) | 48873016235 **success** |
| `OOXML Schema Oracle` | 48873016032 **success** |
| `Deploy Workbench (GitHub Pages)` | 48873016030 **success** |
| `Desktop (Tauri)` (push) | 48873016114 **success** — 패리티 · Windows · macOS 재빌드 전부 통과 |

## 4. 라이브 배포 (GitHub Pages)

- URL: `https://hyangdan2.github.io/PKPilot0026/` → **HTTP 200**
- 자산: `/PKPilot0026/assets/index-DvIIzgHu.js` **200** (553,231 B), `index-DoxYxbT0.css` **200**
- 실제 브라우저 확인(Playwright, 1440×900):

```
status 200 · title "HD2Lab Office Standalone — Workbench"
chips: WO-0005B | 시트 4 · 수식 15 | demo-workbook.xlsx | 브라우저 엔진 | 되돌리기 0 · 다시 0 | 매출 요약
외부 요청: 0
```

즉 배포본에 WO-0005B 변경(플랫폼 어댑터, 동적 `tauri-bridge` 청크)이 실려 있고, 웹은 여전히
외부로 아무 요청도 보내지 않는다. 데스크톱 빌드는 같은 `dist`를 쓰되 `base`만 `./`이다.

## 5. 배포 산출물 (CI 아티팩트)

| 플랫폼 | 파일 | 크기 |
| --- | --- | --- |
| Windows x64 | `HD2Lab Office_1.0.0_x64-setup.exe` (NSIS) | 3,255,031 B (3.10 MiB) |
| Windows x64 | `HD2Lab Office_1.0.0_x64_en-US.msi` | 3,764,224 B (3.59 MiB) |
| macOS arm64 | `HD2Lab Office.app` | 5,703,418 B (5.44 MiB) |
| macOS arm64 | `HD2Lab Office_1.0.0_aarch64.dmg` | 3,608,152 B (3.44 MiB) |

워크스페이스에도 내려받아 두었다(사용자 전달용):
`downloads/PKPilot0026-desktop/{hd2lab-office-windows,hd2lab-office-macos}/`

## 6. A와의 경계

- `RELEASE_MANIFEST.json`의 `G10: PENDING_B`는 그대로다 — B는 WebView GUI 실행을 하지 못했으므로
  PASS로 올리지 않았다. `docs/engineering-b/wo-0005/HANDOFF_TO_A.md` §3에 현재 증거 범위와
  확인 방법을 넘겼다.
- 계약 표면 변화 0 → R1.0 RC 동결에 영향 없음.

## 7. 후속 수정 — 파일 선택 취소 타임아웃 (PO QA F03)

`dc4533e`의 웹 어댑터에 있던 1,200ms 취소 추정을 제거했다(`cancel` 이벤트 판정 + 구형 엔진 대체)
— PR **#38** `4365884`. Muse 독립 QA(`MUSE-QF-20261212-001`)의 회귀 요구에 따라 선택을 2.2초
미루는 E2E를 포함해 실제 파일 선택기 경로 **3건**을 두었고(PR **#39** `3ce60e9`), E2E는 **111/111**이다.
같은 PR에서 README 기준선·함수 수(QF-003)를 정정했다. F04(최소 권한)는 스코프 3폴더 +
실행 중 대화상자·드롭 허용으로 유지한다(§ENGINEERING 10). QF-002(릴리스 매니페스트 재생성)는
A 소관이다.

## 8. 남은 일

1. 실기기(Windows·macOS) 설치·기동·기동시간·RAM 확인 — **NOT RUN**.
2. G10 WebView 패리티 1회 실행 → A의 `RELEASE_MANIFEST` 갱신.
3. 코드 서명·공증(R2.0).
