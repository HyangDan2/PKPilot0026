# WO-R11-B-INTEGRATE — Pickle A 정합(`95107ef3`) 반영 및 게이트 검증 보고

**한눈 요약**: `feat/r11-b-integrate`(`e99bfb3`) 위에 Pickle A의 정합 커밋 `95107ef392758693daae08672eeafba0b689f7f3` 1건을 fast-forward로 반영하고(Draft PR `#66`), 후보 고정 전 남은 게이트(`qa:ooxml:b`·`qa:preservation:b`·`qa:perf:b`·D-8 세션 성능 대조·Playwright)를 실행·기록했다. 단위 842/842(69 files, C13 포함)·타입 검사·빌드·`qa:ooxml:b` 36/36·`qa:preservation:b` 무손실·`qa:perf:b`·Playwright 171/171은 **PASS**, `qa:release-manifest`는 **FAIL 2건(C05 `ENGINE_API.md` 해시·C09 후보 고정 전 제품 경로 변경)** — 둘 다 A의 `build-release-docs.ts` 매니페스트 재생성 몫이며, C13은 PASS다. A의 코어 쓰기 최적화로 D-8 쓰기·undo/redo·reopen이 integrate 대비 **−25~−33%** 개선됐다. `main`/`beta` 머지·푸시, `.github/workflows/*`·`CONTRACT_FREEZE`·`releaseReady` 변경, force-push, 이슈 `#63` 코멘트는 하지 않았다.

---

## 1. 반영 개요

| 항목 | 값 |
| --- | --- |
| 작업 브랜치 · worktree | `feat/r11-b-integrate` · `/workspace/work/pkp0026-r11-integrate` |
| 반영 전 SHA | `e99bfb36522ab7cb7e0d0bcd0c39722a7707d91c` |
| Pickle A 정합 커밋 | `95107ef392758693daae08672eeafba0b689f7f3` `fix(contracts,core,xlsx): R1.1 A·B 정합 — CELL_VALUE·sheet output@1 스키마, D-8 쓰기 중복 비용, gate-a6 흡수` (2026-12-20 23:55:35 +0900) |
| 정합 확인 | `git merge-base` = `e99bfb3…`, `git rev-list --count e99bfb3..95107ef` = **1**, `git merge-base --is-ancestor` exit 0 → e99bfb3 바로 위의 단일 커밋 |
| 반영 방식 | `git merge --ff-only origin/feat/r11-a-b-alignment` — 충돌 0, 새 merge 커밋 없음 |
| 반영 후 브랜치 HEAD(보고서 커밋 전) | `95107ef392758693daae08672eeafba0b689f7f3` |
| PR | https://github.com/HyangDan2/PKPilot0026/pull/66 (Draft 유지, base `beta`) |
| 이번 작업 커밋 | 본 보고서 + `docs/engineering-b/wo-r11-b-integrate/evidence/perf-session-r11-integrate-aligned*.json` + `docs/engineering-b/wo-0004/evidence/{ooxml-validation,xlsx-preservation,perf-node}.json` 재생성분 → `git push origin feat/r11-b-integrate` |

### 절대 제약 준수 확인

- `main`/`beta` 직접 머지·푸시 없음 — `feat/r11-b-integrate`만 푸시.
- `.github/workflows/*` 변경 0건, `docs/release/*` 변경 0건, `packages/contracts/src/freeze.ts` 변경 0건.
- `CONTRACT_FREEZE`: `status: 'amending'`, `frozenAt: null` 유지(변경 없음). `docs/release/RELEASE_MANIFEST.json`: `releaseReady: false` 유지(변경 없음).
- force-push 없음(fast-forward 푸시). PR `#66`은 Draft 유지. 이슈 `#63` 코멘트 미게시(초안은 §6).
- A 소유 패키지(`contracts`·`core`·`opc`·`pptx`·`docx`)는 **A가 푸시한 95107ef 내용을 그대로 받기만** 했고 이번 작업에서 추가 수정하지 않았다.

### 환경 메모

- 도구: Node `v24.22.3`(이전 integrate 측정은 `v24.11.0`, 저장소 `engines` `>=20.19.0`), npm `11.19.1`, Linux x64.
- worktree가 `d0feb1b`에서 shallow(`.git/shallow`)라서 첫 `npx vitest run`에서 C13(`tests/core/wo-r10-hotfix-a.test.ts`)이 FAIL했다 — 원인은 `origin/beta` 이력에 감사 SHA `d942f76`이 없어서(이전 보고의 pre-existing 환경 이슈와 동일). `git fetch --unshallow origin`으로 이력을 복원(현재 `origin/beta` 94 커밋, `d942f76` 조상 확인) 후 842/842 PASS. 코드·테스트 변경은 없다.
- `npx playwright test`는 `LD_LIBRARY_PATH=/workspace/work/chrome-libs2/root/usr/lib/x86_64-linux-gnu npx playwright test`(Chromium headless)로 실행했고, 실행 중 churn된 `docs/engineering-b/wo-0004/evidence/perf-browser.json`은 범위 밖이라 `git checkout`으로 원복했다.

---

## 2. `95107ef3` 변경 요약 (A 정합 — 이전 보고의 A 확인 요청 4건 전부 흡수)

| 영역 | 파일 | 변경 | 이전 B 보고 항목 |
| --- | --- | --- | --- |
| contracts — 입력 스키마 | `packages/contracts/src/xlsx-functions.ts` | `CELL_VALUE`를 계약 타입 `CellValue`(태그드)와 같은 모양으로 정합 — `formula.result`가 태그드 `CellValue` 스키마(깊이 2 전개), 원시 스칼라 `oneOf` 제거 | 이전 §2.3(1)·§5-2 요청 해소 |
| contracts — 출력 스키마 | 〃 | `xlsx.sheet.list/add/rename/remove` `output@1`의 `sheets`를 `{ sheet: string, index: integer≥0 }[]`(`SheetListEntry`)로 R1.0 동결 엔진 출력에 정합 | 이전 §2.3(2)·§5-1 요청 해소 |
| xlsx — B 흡수 제거 | `packages/xlsx/src/schemas.ts` | 임시 흡수 `acceptTaggedFormulaResult`·`TAGGED_CELL_RESULT_SCHEMA` 삭제, `strictInput`이 정본 스키마를 변형 없이 그대로 사용 | — |
| xlsx — 결과 해석 | `packages/xlsx/src/session.ts` | `fromOfficeValue`의 수식 결과는 태그드 `CellValue`만 해석(원시 스칼라 경로 제거, 비태그드 `result`는 `InvalidValueError`) | — |
| core/opc — D-8 쓰기 중복 비용 | `packages/core/src/document.ts` | ① `digestPartsReusing` — 파트 버퍼 참조 불변 재사용으로 바뀐 파트만 SHA-256(undo/redo/execute의 전 파트 재해시 제거) ② `revisionAfter`에 `execute()`가 이미 계산한 `currentRevision.revision` 재사용(같은 바이트 재해시 제거) | 이전 §3 D-8 잔여 "전 ZIP/전 파트 해시 비용" 대응 |
| core/opc — D-8 validate | `packages/opc/src/package.ts` | `validatePackage`가 통계용 `xmlParts`/`binaryParts`만 세고 전 파트 SHA-256 `buildManifest` 재계산 제거 | 〃 |
| core — 버전 정책 | `packages/core/src/batch.ts` | 배치 실행 메타 `functionVersion`을 `'1.0.0'` 하드코딩 대신 `entry.operation.functionVersion` 사용(ENGINE_API §2.3 규칙) | 이전 §2.3(3)·§5-4 요청 해소 |
| tests — gate-a6 흡수 | `tests/core/gate-a6.test.ts` | amending 분기의 R11 신규 26함수 목록(PPTX +6·DOCX +3·XLSX +17)을 A 쪽에서 정리해 흡수 — 이전 B의 17함수 최소 수정분 대체 | 이전 §2.4·§5-3 요청 해소 |
| tests — 정합 테스트 | `tests/core/xlsx-schema-alignment.test.ts` (신규) | 7건: 태그드 `formula.result` 수용/원시 스칼라 거부/B 실행 경계 무변형/엔진 쓰기·읽기 출력 검증/`sheets` 항목 모양/카탈로그 20함수 버전(`functionVersion 1.0.0` ↔ `CONTRACT_VERSION 1.1.0`)/실행 메타 버전 | — |
| docs — 재생성 없음 | `docs/release/ENGINE_API.md` | §7 XLSX manifest 행 2줄 정정("R1.1부터 있음 — 20함수, `XLSX_MANIFEST`·`validateXlsxManifest()`, gate-a6 검증") | C05 FAIL의 직접 원인(매니페스트 재생성 필요) |

- 커밋 메시지대로 `CONTRACT_FREEZE amending`·`releaseReady false`·매니페스트/매트릭스 RC5 기록은 유지됐다(파일 변경 목록: 9파일, +326/−129).

---

## 3. 게이트 · 검증 결과 (실제 실행한 것만 PASS)

| # | 검증 | 명령 | 결과(실측) | 상태 |
| --- | --- | --- | --- | --- |
| 1 | 단위 전체 (Vitest) | `npx vitest run` | **842/842 PASS · 69 files** (Node v24.22.3, 28.7s) — A 정합 신규 7건 + B 12건 포함. C13 PASS(이력 복원 후) | **PASS** |
| 2 | 패키지 타입 검사 | `npx tsc -b packages/tsconfig.json` | exit 0 | **PASS** |
| 3 | 전체 타입 검사 | `npm run typecheck` (packages·node·apps·adapters·cli) | exit 0 | **PASS** |
| 4 | Workbench 빌드 | `npm run build` | exit 0 — `vite build` 501ms, 세션 lazy chunk `session-*.js` 37.58kB(gzip 11.69kB) | **PASS** |
| 5 | 릴리스 매니페스트 점검 | `npm run qa:release-manifest` | **11/13 PASS · SKIP 0 · FAIL 2** (exit 1). FAIL: **C05** `docs/release/ENGINE_API.md` 해시 `cc432e53b749…` ≠ 매니페스트 `25fefa241f97…`(A `95107ef` 개정분 — 매니페스트 재생성 전), **C09** 감사 `30a0d21` 이후 제품 경로 변경(A·B R1.1 통합 변경 — 후보 고정 전 정상). **C13 PASS**: 제품 `30a0d21` · 감사 `origin/beta@d942f76` · `origin/beta` 현재 `d0feb1b`. C06은 PASS하나 R1.0 수치 `40·34·3=77` 기준(§5-1) | **FAIL** (A 소유 매니페스트 재생성 몫) |
| 6 | OOXML 스키마 스윕 | `npm run qa:ooxml:b` | exit 0 — Golden 18종 원본 + 편집 산출물 18종 = **36/36 valid · invalid 0** (`ooxml-validate@0.0.5` Open XML SDK, `OOXML_VALIDATE_SKIP_ATTESTATION=1`). 증빙 `docs/engineering-b/wo-0004/evidence/ooxml-validation.json` 갱신 | **PASS** |
| 7 | XLSX 원본 보존 계측 | `npm run qa:preservation:b` | exit 0 — 픽스처 18 · 파트 203 · **비대상 변경 0 · 유실 0 · 회귀 0 · 객체 유실 0 · 재개방 차이 0**, no-op 바이트 18종 전부 100% 동일. 증빙 `docs/engineering-b/wo-0004/evidence/xlsx-preservation.json` 갱신 | **PASS** |
| 8 | Node 성능 하네스 | `npm run qa:perf:b` | exit 0 — XLSX 4·PPTX 3·DOCX 3 = 10픽스처 완주. XLSX: 14-large-2000 import 72.66·discovery 0.33·command 0.10·export 119.12·reopen 68.77ms / synthetic-5000 import 177.17·discovery 0.56·command 0.26·export 319.72·reopen 193.91ms (중앙값). 증빙 `perf-node.json` 갱신 | **PASS** |
| 9 | D-8 세션 커널 성능(정합 후) | `npx tsx docs/engineering-b/wo-r11-b-xlsx/perf-session.ts r11-integrate-aligned` (+`…-run2`) | 4픽스처 × 5회 중앙값, 2회 실행 안정(§4 표). 증빙 `docs/engineering-b/wo-r11-b-integrate/evidence/perf-session-r11-integrate-aligned{,-run2}.json` | **PASS** |
| 10 | Playwright E2E | `LD_LIBRARY_PATH=…/chrome-libs2/root/usr/lib/x86_64-linux-gnu npx playwright test` | **171 passed (1.2m)** — 15 spec 전부(workbench-xlsx·b2·b3·r11-b-indep·office·hotfix·rc4-mode·ui p0/p1·perf·responsive·security·real-files·desktop-adapter·workbench 스모크), 실패 0. churn `perf-browser.json` 원복 | **PASS** |
| 11 | OS 실제 한글 IME | — | 실기기 필요 | **NOT RUN** |
| 12 | Desktop G10 실기(Windows x64·macOS arm64 Tauri) | — | Owner UAT/PO 이관 항목 | **NOT RUN** |
| — | Claude Duet 독립 QA · PO UAT · Release 결정 | — | 후보 고정 후(§5) | **NOT RUN** |

참고(증빙 재생성에 따른 관찰 1건): `xlsx-preservation.json`의 `18-external-links` `objects.externalLink`가 이전 증빙(`b7dd229`, 12-11)에서 `2`로 세어졌다가 이번 실행에서 `1`로 기록됐다 — 해당 픽스처 파트는 `xl/externalLinks/externalLink1.xml` + `_rels/externalLink1.xml.rels`이고 현재 계측기는 `.xml`만 세어 `1`이 정확하다(편집 전후 모두 `1`·`lost: []`, 기존 증빙의 계수 흔적). 파트 보존 결과(유실 0)에는 영향 없음.

---

## 4. D-8 쓰기 성능 대조 (A 코어 쓰기 최적화 적용 후)

하네스: `docs/engineering-b/wo-r11-b-xlsx/perf-session.ts` (1회 워크오프 + 5회 중앙값). 단위 ms.
라벨: **baseline**=`beta@d0feb1b` · **after**=R1.1 B 구현(PR #65, beta core) · **integrate**=`e99bfb3`(A 정본 core + `mutates:false` + 히스토리 메타) · **aligned**=`95107ef`(A 정합 — `v24.11.0`로 측정한 baseline/after/integrate와 달리 aligned는 `v24.22.3`에서 측정, 부 버전 차이 유의).

### 14-large-2000 (69,883B)

| 항목 | baseline | after | integrate (run1 / run2) | aligned (run1 / run2) | Δ integrate→aligned | Δ after→aligned |
| --- | --- | --- | --- | --- | --- | --- |
| open | 154.93 | 152.30 | 169.10 / 172.28 | **124.27 / 114.65** | −26.5% | −18.4% |
| sheet.list | 0.72 | 64.54 | 1.00 / 0.85 | **0.40 / 0.39** | −60.0% | −99.4% |
| sheet.read | 1.97 | 64.44 | 3.76 / 3.31 | **3.01 / 2.04** | −19.9% | −95.3% |
| **cell.set** | 53.27 | 115.44 | 128.93 / 130.66 | **85.90 / 81.39** | **−33.4%** | −25.6% |
| **range.set** | —(미지원) | 115.08 | 120.37 / 126.37 | **81.33 / 76.95** | **−32.4%** | −29.3% |
| **undo** | 0.99(†) | 173.26 | 180.88 / 181.12 | **127.37 / 120.75** | **−29.6%** | −26.5% |
| **redo** | 1.00(†) | 170.83 | 185.61 / 181.50 | **127.72 / 118.65** | **−31.2%** | −25.2% |
| export | 24.16 | 6.06 | 6.29 / 6.11 | **5.07 / 5.05** | −19.4% | −16.3% |
| **reopen** | 135.46 | 145.46 | 154.79 / 162.42 | **112.28 / 105.49** | **−27.5%** | −22.8% |

### synthetic-5000 (186,209B)

| 항목 | baseline | after | integrate (run1 / run2) | aligned (run1 / run2) | Δ integrate→aligned | Δ after→aligned |
| --- | --- | --- | --- | --- | --- | --- |
| open | 323.03 | 357.04 | 381.04 / 382.90 | **275.17 / 268.91** | −27.8% | −22.9% |
| sheet.list | 1.33 | 135.86 | 1.50 / 1.50 | **0.57 / 0.62** | −62.0% | −99.6% |
| sheet.read | 5.79 | 139.13 | 4.73 / 5.91 | **3.06 / 4.12** | −35.3% | −97.8% |
| **cell.set** | 134.92 | 289.78 | 314.88 / 320.16 | **210.09 / 208.32** | **−33.3%** | −27.5% |
| **range.set** | —(미지원) | 305.08 | 317.29 / 306.82 | **218.57 / 215.62** | **−31.1%** | −28.4% |
| **undo** | 1.29(†) | 462.44 | 503.62 / 478.69 | **349.80 / 353.99** | **−30.5%** | −24.4% |
| **redo** | 1.81(†) | 469.66 | 503.62 / 496.63 | **349.66 / 350.52** | **−30.6%** | −25.6% |
| export | 61.82 | 16.84 | 18.50 / 16.80 | **14.12 / 13.83** | −23.7% | −16.2% |
| **reopen** | 334.47 | 393.04 | 436.38 / 431.40 | **313.53 / 313.21** | **−28.2%** | −20.2% |

소형(참고, aligned run1): `01-minimal` open 2.66 / list 0.04 / read 0.04 / cell.set 2.60 / range.set 2.47 / undo 2.52 / redo 2.69 / export 0.23 / reopen 2.61ms · `15-mixed-complex` 4.06 / 0.07 / 0.04 / 4.03 / 3.88 / 4.03 / 4.35 / 0.42 / 4.21ms (integrate 대비 −34~−49%).

(†) baseline의 `undo`/`redo`(0.02~1.81ms)와 `range.set` 미기재는 엔진 히스토리·`xlsx.range.set`이 아직 커널에 없던 시점의 무효 반환/미지원이라 성능 비교 대상이 아니다. 쓰기·undo/redo·reopen의 유효 비교는 after/integrate → aligned다.

**해석**
- **A의 core/opc D-8 최적화(파트 다이제스트 재사용·완료 리비전 재해시 제거·validatePackage 전 파트 SHA-256 제거) 랜딩 효과**: 14-large-2000에서 `cell.set` 128.93→**85.90ms(−33.4%)**, `range.set` 120.37→**81.33ms(−32.4%)**, `undo` 180.88→**127.37ms(−29.6%)**, `redo` 185.61→**127.72ms(−31.2%)**, `reopen` 154.79→**112.28ms(−27.5%)**, `open` 169.10→**124.27ms(−26.5%)**; synthetic-5000도 `cell.set` 314.88→**210.09ms(−33.3%)**, `undo` 503.62→**349.80ms(−30.5%)**, `redo` 503.62→**349.66ms(−30.6%)**, `reopen` 436.38→**313.53ms(−28.2%)**, `open` 381.04→**275.17ms(−27.8%)**. run2도 ±5% 이내로 안정.
- **읽기(`mutates:false`) 유지 — 그리고 더 빨라짐**: 14-large `sheet.list` 0.40ms·`sheet.read` 3.01ms, synthetic `sheet.list` 0.57ms·`sheet.read` 3.06ms (after 대비 list −99.4/−99.6%, read −95.3/−97.8%). 소형 픽스처도 list/read 0.04~0.07ms로 baseline 수준.
- **baseline 대비 잔여**: `cell.set`은 baseline 53.27/134.92ms 대비 아직 1.61×/1.56× (85.90/210.09ms — 커널 트랜잭션·검증·히스토리 스냅샷·패키지 직렬화 비용). `export`는 baseline 대비 −79.0%/−77.2%, `reopen`은 −17.1%/−6.3%, `open`은 −19.8%/−14.8%. `undo`/`redo`는 baseline이 엔진 히스토리 이전 수치라 직접 비교 불가(엔진 undo 1단계당 127.37/349.80ms — 후보 고정 전 남은 쓰기 경로 비용은 A·PO 판단 항목으로 유지).
- `editHeapDeltaBytes`는 GC 미강제라 회차 간 부호가 바뀐다(aligned run1 −3,132KB/run2 −3,214KB 등) — 추세 해석은 후보 게이트 재측정에서 확정.

---

## 5. 남은 후보 고정 · PO · Duet 게이트

1. **A — `build-release-docs.ts` 매니페스트·문서 재생성**: 현재 `qa:release-manifest` FAIL 2건의 직접 원인.
   - **C05**: `docs/release/ENGINE_API.md`가 `95107ef`에서 개정돼(§7 XLSX manifest 행) 매니페스트 기대 해시(`25fefa24…`)와 실물 해시(`cc432e53…`)가 어긋남 → `RELEASE_MANIFEST.json`·`PO_UAT_HANDOFF.md`·`CAPABILITY_MATRIX.md`·`evidence/*` 재생성 필요.
   - **C09**: 감사 SHA `30a0d21`(R1.0-RC5) 이후 제품 경로(`apps/workbench`, `packages/*`, `tests/*` 등 A·B R1.1 변경)가 바뀜 — 후보 고정과 함께 매니페스트를 R1.1 후보로 재생성해야 해소.
   - **C06 함수 수 77→103**: `release-manifest-check.mjs` C06이 R1.0 수치(`pptx 40 · docx 34 · xlsx 3 = 77`)를 하드코딩한다. R1.1 `CONTRACT_VERSION 1.1.0` additive 26함수(PPTX +6 → 46, DOCX +3 → 37, XLSX +17 → 20)로 **103함수**가 맞고, `tests/core/gate-a6.test.ts`의 `R11_NEW_FUNCTIONS` 26함수 목록과 일치한다 — 생성기·검사기·매트릭스 C06 기대값 갱신은 A 몫.
2. **A/PO — `CONTRACT_FREEZE` 동결 전환**: `status: 'amending'`, `frozenAt: null` 유지 중. 후보 SHA·고정일(`frozenAt`)과 함께 `'rc-frozen'`(R1.1-RC1) 승격, 그리고 `RELEASE_MANIFEST.json` `releaseReady: true` 승격은 PO/A 결정 사항(현재 `releaseReady: false`).
3. **B/A 협의 잔여 — `office.ts` 엔진 직접 import 4개**: `apps/workbench/src/lib/office.ts`의 `@pkpilot0026/pptx`, `@pkpilot0026/docx`, `@pkpilot0026/pptx/create`, `@pkpilot0026/docx/create` 4개(PPTX·DOCX 엔진 클래스 직접 생성)는 `tests/core/wo-r11-b-boundary.test.ts`의 `KNOWN_ENGINE_PACKAGE_IMPORTS`로 고정한 A 계약 세션 경계 연동 협의 항목으로 남아 있다. XLSX 편집 직접 import 허용 목록은 0건·`SnapshotHistory` 0건 유지.
4. **OS 실제 한글 IME**: 조합 중·조합 확정 경로 실기기 검증 — **NOT RUN**.
5. **Desktop G10 실기(Owner UAT/PO)**: Windows 10/11 x64+WebView2·macOS 12+ arm64 Tauri(GUI 닫기 3경로·네이티브 대화상자·권한 실효·기동/메모리·설치본 SHA) — **NOT RUN**, `desktop-gui.json` 부재로 C11 `NOT_RUN → G10 PENDING_B` 유지.
6. **Claude Duet 독립 QA · PO UAT · Release**: 위 1~5와 후보 고정 뒤 진행. 현재 후보는 R1.0-RC5(`30a0d21`), R1.1 통합 후보 미지정.
7. **기능 한계 기록 유지(이전 보고 §5-7)**: 시트 복제의 메모·열 너비·틀 고정 미복제(`xlsx.sheet.duplicate` 부재, R1.2 후보), 배치 패널의 `chart-title`·`table-update` 미지원 처리, `xlsx.range.style` borderId=0 한계, `xlsx.sheet.rename` 시트 참조 미갱신.
8. **D-8 잔여(코어 소유)**: `cell.set` baseline 대비 1.6× 잔여 비용(위 §4) — 후보 고정 전 재측정 또는 코어 추가 최적화 판단.

---

## 6. 이슈 #63 코멘트 초안 (게시하지 않음 — 보고서에만 남김)

> **Pickle B — R1.1 A 정합(`95107ef`) 반영 및 게이트 검증 보고 (초안)**
>
> - 브랜치 `feat/r11-b-integrate`(Draft PR `#66` → `beta`). Pickle A 정합 커밋 `95107ef392758693daae08672eeafba0b689f7f3` 1건을 `e99bfb3` 위에 fast-forward 반영(`merge-base = e99bfb3`, `rev-list count = 1`, 충돌 0). 정합은 `CELL_VALUE` 태그드 스키마·`sheets: {sheet,index}[]` 출력·`acceptTaggedFormulaResult` 제거·core/opc D-8 쓰기 중복 비용 제거·gate-a6 R11 26함수 흡수·정합 테스트 7건 추가·`ENGINE_API.md` §7 2줄 정정.
> - 게이트(Node v24.22.3): Vitest **842/842 PASS (69 files, C13 포함)** · `tsc -b packages/tsconfig.json` PASS · `npm run typecheck` PASS · `npm run build` PASS · Playwright **171/171 PASS (1.2m, 15 spec)** · `qa:ooxml:b` **36/36 valid** · `qa:preservation:b` **18픽스처 203파트 무손실·비대상 변경 0·재개방 차이 0** · `qa:perf:b` exit 0 · `qa:release-manifest` **11/13 PASS · FAIL 2**(C05 `ENGINE_API.md` 해시 — A `95107ef` 개정분 매니페스트 미재생성, C09 감사 `30a0d21` 이후 제품 경로 변경 — 후보 고정 전). OS 실제 IME·Desktop G10 실기·Duet/PO UAT는 NOT RUN.
> - D-8 세션 성능(aligned vs integrate, 중앙값 ms): 14-large-2000 `cell.set` 128.93→**85.90(−33.4%)**, `range.set` 120.37→**81.33(−32.4%)**, `undo` 180.88→**127.37(−29.6%)**, `redo` 185.61→**127.72(−31.2%)**, `reopen` 154.79→**112.28(−27.5%)**, `open` 169.10→**124.27(−26.5%)**; synthetic-5000 `cell.set` 314.88→**210.09(−33.3%)**, `undo` 503.62→**349.80(−30.5%)**, `redo` 503.62→**349.66(−30.6%)**, `reopen` 436.38→**313.53(−28.2%)**; 읽기 `sheet.list` 0.40/0.57ms·`sheet.read` 3.01/3.06ms 유지. baseline 대비 `cell.set`은 아직 1.6×.
> - 남은 것: A `build-release-docs.ts` 재생성(C05·C09·C06 `77→103` — PPTX 46·DOCX 37·XLSX 20), `CONTRACT_FREEZE` `amending→rc-frozen`·`releaseReady: true`(PO/A), `office.ts` PPTX/DOCX 엔진 직접 import 4개(A 협의), OS 실제 IME, Desktop G10 실기, 이후 Claude Duet 독립 QA·PO UAT. `main`/`beta` 머지·`.github/workflows/*`·`docs/release/*`·force-push·이슈 코멘트는 하지 않았다.
> - 상세: `docs/engineering-b/wo-r11-b-integrate/ALIGNMENT_GATE_REPORT.md`, 증빙 `docs/engineering-b/wo-r11-b-integrate/evidence/perf-session-r11-integrate-aligned*.json`, `docs/engineering-b/wo-0004/evidence/{ooxml-validation,xlsx-preservation,perf-node}.json`.
