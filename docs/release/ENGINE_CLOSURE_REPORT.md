# ENGINE CLOSURE REPORT — R1.0 RC

> **이 문서는 WO-0006A Engine Closure 시점의 판정 기록이다.** 이후 R1.0 후보는
> `docs/engineering-a/wo-0006/evidence/release-candidate.json`(단일 출처)과
> `RELEASE_MANIFEST.json` `candidate{}`·`audit{}`가 기술한다 — WO-R10-HOTFIX-A 이후 후보·설치본
> 표는 생성기가 채운다. 아래 본문의 `7cc3beb`·설치본 run #48943666310·C01~C09 9/9는 그 시점의 사실이고,
> 현재 후보의 판정은 `npm run qa:release-manifest`(C01~C13)가 낸다.

**PKPilot0026 — Office Standalone** · WO-0006A Engine Closure & Integrated Release Handoff
계약 **v1.0.0 (rc-frozen)** · 엔진 함수 **77개** · 최종 SHA는 `RELEASE_MANIFEST.json` `source{}` — 그 커밋이 이 문서가 기술하는 제품 트리다(WO-0006A G04 PASS `deb0aa0` + WO-0005B 데스크톱 셸 `dc4533e` + WO-UI-0001 P0/P1 `7cc3beb` 이후 트리)
판정 표는 `RELEASE_MANIFEST.json`의 `gates[]`와 1:1이다.
판정 표는 `RELEASE_MANIFEST.json`의 `gates[]`와 1:1이다.

이 문서는 **"릴리스 후보로 닫을 수 있는가"** 에 대한 답이다. 각 Gate는 증거 파일을 가리키며,
증거 없이 PASS로 적은 항목은 없다. 미완 항목은 `PENDING_B`로 남겼다.

## 1. 최종 판정 요약

| 구분 | 결과 |
| --- | --- |
| Engineering Gate | **14 PASS · 1 PENDING_B · 0 FAIL** (G01~G15) |
| RC 상태 | **HOLD — PO UAT 대기 · `releaseReady: false`** — 남은 항목은 G10(데스크톱 실기) 하나다 |
| 후보 트리 | `7cc3beb` (PR #46 스쿼시, WO-UI-0001 Phase 1·2 포함) — 이후 beta 커밋은 문서 전용 |
| 계약 | **v1.0.0 동결** — 0.5.0 대비 시그니처·스키마 변화 0건 |
| 산출물 | 엔진 7패키지 + CLI 20명령 + 문서 5종(`docs/release`) + PO UAT 인계서 1종 + wo-0006 보고 3종 |

## 2. Gate 판정 (G01~G15)

| Gate | 항목 | 판정 | 증거 |
| --- | --- | :---: | --- |
| G01 | Common Engine 독립 실행 | **PASS** | `tests/core/gate-a6.test.ts` · `tests/core/purity.test.ts` |
| G02 | PPTX 생성·조회·편집·저장 | **PASS** | `tests/core/gate-a6.test.ts` · `packages/pptx/test/*` |
| G03 | DOCX 생성·조회·편집·저장 | **PASS** | `tests/core/gate-a6.test.ts` · `packages/docx/test/*` |
| G04 | B의 XLSX Engine 계약 호환 | **PASS** | `evidence/xlsx-contract.json` (14/14) |
| G05 | Document Preservation | **PASS** | `docs/engineering-a/wo-0004/evidence/preservation-metrics.json` (35/35) |
| G06 | Transaction / Revision | **PASS** | `tests/core/gate-a6.test.ts` |
| G07 | Package Integrity | **PASS** | `qa:ooxml` · `tests/core/gate-a6.test.ts` |
| G08 | Browser / Node Parity | **PASS** | `npm run qa:parity` · `docs/engineering-a/wo-0005/evidence/parity.json` (16/16) |
| G09 | Static Workbench Integration | **PASS** | `npm run test:e2e` (후보 7cc3beb, CI run 48943666266 · Playwright 145/145) |
| G10 | Desktop WebView Integration | **PENDING_B** | `docs/release/PO_UAT_HANDOFF.md` · `PICKLE-B-BLOCKED-20261212-001.md` §2 · run #48943666310 |
| G11 | Security / Invalid Input | **PASS** | `tests/core/hardening.test.ts` · `tests/core/gate-a6.test.ts` |
| G12 | OSS License Compliance | **PASS** | `docs/release/OSS_LICENSE_REPORT.md` · `evidence/oss-licenses.json` |
| G13 | Full Engine Regression | **PASS** | `evidence/regression.json` |
| G14 | API / Capability / Release Docs | **PASS** | `docs/release/*` 5종 · `docs/engineering-a/wo-0006/*` |
| G15 | Final SHA 및 B 인수 | **PASS** | `RELEASE_MANIFEST.json` `source{}` · `HANDOFF_TO_B.md` |

## 3. 남은 항목 — G10 하나

### 3.1 G04 (종료) — XLSX `changedParts` 누락 1건, B 수정 완료

- **했던 현상**: `xl/sharedStrings.xml`이 없던 워크북에 처음 셀을 쓰면 엔진이 sharedStrings 파트를
  새로 만들면서 `[Content_Types].xml`에 Override를 추가하는데, 성공 응답의 `meta.changedParts`에
  `[Content_Types].xml`이 빠졌다(CC-03 위반 — "여기 없는 파트는 입력과 바이트 동일" 보증이 깨짐).
- **B가 한 일**(WO-0004B, `packages/xlsx/src/session.ts`): `#writeChangedParts()`가 쓰기 전후
  파트 매니페스트를 잡아 `diffManifests()`의 added/changed/removed를 changedParts의 **유일한 원천**으로
  삼도록 바꿐다. 콘텐츠 타입·관계 재작성 같은 부수 변경이 자동으로 포함되고, "아무 파트도 안 바뀜"이면
  빈 배열을 그대로 보고한다(열 때부터의 누적 diff 폴백 제거 — 과다 보고 방지).
- **A 검증**(`beta` `13ec086`): `npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts`
  → **14/14 PASS**. XC-07 상세 `changed=4, 실제=4, 누락=[], rev=sha256:74fbeaadd0c5:9674`,
  `reportedChangedParts`에 `[Content_Types].xml`이 포함됐다. B 회귀 테스트도 2건 있다
  (`packages/xlsx/test/g04-changed-parts.test.ts`).
- **증빙**: `evidence/xlsx-contract.json` · `evidence/gates.json`(G04 `PASS`) ·
  B 보고 `docs/engineering-b/wo-0004/{QA_REPORT,ENGINEERING_REPORT}.md`.
- **테스트 조임**: WO-0006A의 "허용되는 유일한 결함(XC-07)" 예외를 걷어내고, 이제 14검사 중 한 건이라도
  실패하면 G04 테스트가 깨지게 했다(`tests/core/gate-a6.test.ts`).

### 3.2 G10 (PENDING_B) — Tauri WebView 실행

- WO-0005B(B5)에서 데스크톱의 **앞부분은 닫혔다**: Tauri 셸·파일 접근 어댑터가 들어왔고,
  Windows(.exe/.msi)와 macOS(.app/.dmg) 번들이 CI(`desktop.yml`)에서 실제로 빌드됐다
  (sha256은 `docs/engineering-b/wo-0005/evidence/desktop-artifacts-*.json`).
- **후보 커밋의 지정 설치본**: Actions run [#48943666310](https://github.com/HyangDan2/PKPilot0026/actions/runs/48943666310)
  (head `7cc3beb`, success)의 아티팩트 6종 — Windows ZIP 6,888,070 B(`ba6ed88e…`), MSI 3,801,088 B(`e8f9686d…`),
  NSIS EXE 3,296,019 B(`35b13562…`), macOS ZIP 7,281,830 B(`c6be7422…`), DMG 3,650,504 B(`f558befa…`),
  App binary 5,650,592 B(`72dbe121…`). B의 `PICKLE-B-BLOCKED-20261212-001` §2 표와 **6/6 일치**하며,
  A가 API digest·로컬 `sha256sum`으로 재확인했다(6종 표는 `docs/release/PO_UAT_HANDOFF.md` §2).
- 파일 접근 패리티는 웹(Chromium) ↔ 데스크톱(Node 실제 FS) 4/4 `webSame=true`, 저장 바이트 = `exportDigest`다
  (`desktop-parity.json`, 후보 커밋 CI job 150534324232에서 재확인).
- **남은 것**: WebView GUI 안에서 엔진을 돌린 실행 증거가 없다(B5 QA §7 NOT RUN). 설치→첫 실행,
  기동 시간·RAM, 창 닫기 취소·저장창 취소·실제 쓰기 실패, 코드 서명·공증도 NOT RUN이다.
  PO가 이 실기 검증을 **PO UAT로 이관**했으므로(`WO-UI-0001-G10-A` §1), 채울 양식과 설치본·해시·12개 항목 시나리오를
  `docs/release/PO_UAT_HANDOFF.md`에 넘겼다. G10은 `PENDING_B`, `desktop.guiExecution`도 `NOT_RUN`이며
  `releaseReady: false`다 — 실 GUI 실행 증빙(`docs/engineering-b/wo-0005/evidence/desktop-gui.json`)이
  생기기 전에는 PASS로 올리지 않는다.

### 3.3 릴리스 기록 정합 — F06 (MUSE-QF-20261212-002)

- **지적**: 매니페스트가 `source.*` = `deb0aa0`을 가리켜, wo-0005b(`dc4533e`)에서 들어온 데스크톱 작업이
  릴리스 기록 밖에 있었다. 제품 동작 결함은 아니고 릴리스 문서 결함이다.
- **교정**: 생성기(`build-release-docs.ts`)가 매니페스트에 `components[]`·`desktop{}`·`releaseRecord{}`를 포함해
  "어느 트리를 말하는지"와 데스크톱 커버리지를 기록하고, `source.commit` = `betaHead` = `verifiedHead` = 실제
  머지 커밋으로 고정했다(문서 전용 후속 커밋 위에서).
- **재발 방지**: 생성기가 산출 직후 `release-manifest-check.mjs`로 스스로를 검사한다(C01~C09).
  `source` SHA가 갈라지거나, 기술한 커밋 뒤에 제품 경로(`packages`·`apps`·`adapters`·`tests`·`scripts`·`fixtures`·루트 설정)가
  바뀌면 생성이 실패한다. 수동 검사는 `npm run qa:release-manifest`.

### 3.4 RC 증빙 정리 — 후보 `7cc3beb` (WO-UI-0001-G10-A REV.00)

- **무엇이 어긋나 있었나**: 매니페스트는 `501a323`을 가리켰는데, 그 뒤 WO-UI-0001 Phase 1·2가
  `apps/workbench`·`tests/**`를 바꿔 제품 트리가 전진했다. 같은 F06 패턴이 다시 생길 자리였고,
  C09(기술 커밋 이후 제품 경로 무변경)가 FAIL로 잡았다(교정 전 8/9 PASS).
- **교정**: `source.commit` = `betaHead` = `verifiedHead` = **`7cc3beb`**(제품 변경이 끝난 마지막 커밋)로 고정하고,
  증빙 출처를 커밋 단위로 갈라 적었다 — `evidence/regression.json` `composition`·`provenance`,
  `evidence/evidence-provenance.json`, `evidence/gates.json` 각 note.
  - 후보 7cc3beb에서 직접 실행: typecheck·Vitest 596/596·build·Playwright 145/145(CI run 48943666266),
    OOXML 오라클 48+1(run 48943666297), 데스크톱 파일 접근 패리티 4/4(run 48943666310).
  - 501a323 실행분 승계: preservation 35/35·parity 4런타임·G04 14/14·OSS 차단 0건 —
    `501a323..7cc3beb` 사이 `packages`·`adapters`·`scripts`·`fixtures`·루트 설정 **0줄**이라 같은 바이트 측정이다.
- **재빌드 금지 준수**: `npm run build`·E2E 재실행을 하지 않았다. 문서·증빙만 갱신했고
  `7cc3beb..beta` 제품 경로 변경 0줄을 `git diff`로 재확인했다.
- **C09 결과**: `npm run qa:release-manifest` C01~C09 **9/9 PASS**, 원문은
  `docs/engineering-a/wo-0006/evidence/c09-release-manifest-20261212.json`. **C09 PASS는 출처 일치 판정일 뿐
  G10이나 릴리스 PASS가 아니다** — `releaseReady: false`가 그 사실을 문서에 못 박는다.

## 4. 동결 이후 변경 금지선

| 대상 | 규칙 |
| --- | --- |
| 공개 함수 시그니처 | 결함 교정 외 변경 금지 |
| 입력·출력 스키마 필수 필드 | 변경·삭제는 PO 승인 |
| 오류 코드 의미 | 변경·삭제 금지(추가는 가능) |
| 리비전 형식 | `sha256:<12hex>:<byteLength>` 고정 |
| RuntimeAdapter | 비호환 변경은 PO 승인 |

동결 기록은 코드에 있다 — `packages/contracts/src/freeze.ts`(`CONTRACT_FREEZE`·`CONTRACT_FROZEN_AREAS`).

## 5. PO UAT로 넘기는 것

전체 양식·설치본 링크·해시·기록 표는 **`docs/release/PO_UAT_HANDOFF.md`**에 있다.

1. **데스크톱 실기**(G10) — 지정 설치본 run #48943666310의 Windows x64 / macOS arm64 번들로
   설치 → 첫 실행(시간) → 유휴 RAM → 3형식(PPTX·DOCX·XLSX) 열기→편집→저장(네이티브)→재개방 →
   미저장 XLSX 3경로(창 닫기 취소 · 저장창 취소 · 통제된 실제 쓰기 실패). 폐기 가능한 테스트 파일만 쓴다.
2. **정적 Workbench**(https://hyangdan2.github.io/PKPilot0026/)에서 같은 3형식 시나리오 — `docs/engineering-a/wo-0006/QA_REPORT.md` §6.
3. **XLSX 계약 호환**(G04)이 이 빌드에서도 유지되는지 — `npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts`가
   14/14 PASS를 내야 한다(셀 편집 응답의 `changedParts`가 실제 변경 파트와 같아야 함).

PO 승인 전 `main` 병합·정식 태그·정식 릴리스 발행은 하지 않는다(워크오더 §6).
