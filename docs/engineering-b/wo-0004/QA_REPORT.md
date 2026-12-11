# WO-0004B — QA Report

**PKPilot0026 — Office Standalone R1.0** · Pickle B · Gate **B4**
작성 2026-12-12 · 착수 `beta` **`b7dd229`** → 통합 `beta` **`103a2d9`**(WO-0006A 계약 v1.0.0) · 브랜치 `feat/wo-0004-b`

## 1. 게이트 판정

| Gate 항목 | 결과 | 증거 |
| --- | --- | --- |
| `npm run typecheck` | **PASS** (packages·node·apps·adapters·cli) | §3 |
| `npm test` (Vitest) | **PASS 527/527** · 47 files | §3 |
| `npm run qa:ooxml` | **PASS** 48 긍정 + 1 부정 통제 | §4 |
| `npm run test:e2e` (Playwright) | **PASS 108/108** · 9 files | §5 |
| `npm run build` | **PASS** (Vite production, 워커 chunk 포함) | §3 |
| `npm run qa:preservation:b` | **PASS** 18종 · 비대상 변경 0 · 유실 0 · 재개방 차이 0 | §6 |
| `npm run qa:ooxml:b` | **PASS** 36/36 valid | §4 |
| `npm run qa:perf:b` | **PASS** 10픽스처 계측 | §7 |
| LibreOffice 렌더 비교 | **NOT RUN** — 컨테이너 미설치 | §8 |
| WO-0006A G04 | **PASS 14/14** (`xlsx-contract-report.ts`) | §3.1 |
| Gate B4 종합 | **PASS** (LibreOffice 대체 검증 포함) | — |

## 2. 환경

| 항목 | 값 |
| --- | --- |
| OS | Linux (Debian 계열 컨테이너) · 4 vCPU (AMD EPYC 9R14) |
| Node | v24.11.0 (저장소 engines `>=20.19.0`, CI는 20·24 매트릭스) |
| npm | 11.6.1 |
| Python(픽스처) | 3.12.16 · openpyxl 3.1.5 |
| 브라우저 | Playwright Chromium headless shell **1259** (E2E), Playwright 1.66 |
| 브라우저 라이브러리 | 컨테이너에 `libnspr4`·`libnss3`·X 라이브러리가 없어 Debian `.deb`를 작업 폴더에 풀어 `LD_LIBRARY_PATH`로 보충했다(저장소·CI 무관, 기존 B 게이트와 같은 방식) |
| Open XML SDK | `ooxml-validate@0.0.5` (npx, `OOXML_VALIDATE_SKIP_ATTESTATION=1`) |
| LibreOffice | **없음** |

## 3. 정적 검사 · 단위 테스트 · 빌드

```
npm run typecheck   → 통과 (오류 0)
npm test            → Test Files 47 passed (47) · Tests 527 passed (527)
                      (beta 103a2d9의 498 + B 신규 29)
npm run build       → vite v8.4.2 · 178 modules · built in 1.6s
                      (xlsx-worker chunk 분리 확인: assets/xlsx-worker-*.js)
```

신규 단위 테스트 29건:

| 파일 | 건수 | 내용 |
| --- | ---: | --- |
| `packages/xlsx/test/b408-preservation.test.ts` | 2 | 18종 보존 계측 임계값(파트 유실·비대상 변경·기능 회귀·재개방 차이 0) + 매크로/OLE/외부링크 객체 유지 |
| `packages/xlsx/test/b410-security.test.ts` | 22 | 경계 13종 기대 코드 · ZIP64/중복/탈출/폭탄(양방향) · 암호화 · 패키지 경로 방어 · 외부 Relationship 미접근 · 실패 후 원본 불변 |
| `packages/xlsx/test/g04-changed-parts.test.ts` | 2 | sharedStrings 신규 생성 시 `[Content_Types].xml` 포함(CC-03) · 같은 값 재쓰기 changedParts `[]` |
| `packages/xlsx/test/charref-decoding.test.ts` | 3 | XML 숫자 문자 참조(10진·16진) · 골든 한글 헤더 · 편집·저장·재개방 이중 인코딩 없음 |

기존 테스트 2건은 **의도된 코드 정규화** 때문에 기대값을 바꿨다.

- `browser-codec.test.ts` — `assertXlsx`가 `not-opc` → `INVALID_PACKAGE`
- `browser-engine.test.ts` — `openWorkbook`이 `not-zip` → `INVALID_PACKAGE`

`vitest.config.ts`에 `testTimeout 20s`·`hookTimeout 30s`를 두었다. CLI 테스트가 프로세스를
띄우는데 병렬 실행에서 기본 5초를 넘겨 간헐 실패했다(기능 문제 아님, 기존에도 있던 여유 부족).

### 3.1 WO-0006A G04 (A 인계 결함)

```
npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts
→ G04 XLSX 계약 호환성: 14/14 PASS
```

수정 전 13/14(XC-07에서 `[Content_Types].xml` 누락) → 수정 후 14/14. `docs/engineering-a`의
증빙 파일은 B가 덮어쓰지 않았다(A가 재생성·게이트 갱신).

## 4. Open XML SDK (스키마 오라클)

```
npm run qa:ooxml:b  → 총 36 · valid 36 · invalid 0
npm run qa:ooxml    → 긍정 통제 48건 · 부정 통제 1건 ✓
```

- `qa:ooxml:b`: Golden 18종 원본 + 각각 셀 1개 편집 산출물 18종. 증빙 `evidence/ooxml-validation.json`.
- `qa:ooxml`: 기존 오라클에 Golden 36건을 추가했다(데모/세션/패키지/고급/대형/PPTX/DOCX 유지).
  부정 통제(`[Content_Types].xml` 제거)는 여전히 invalid로 잡힌다.

## 5. E2E (Playwright) — 107/107

`--workers=1`(CI와 동일) 기준 파일별 실행 결과.

| Spec | 건수 | 결과 | 내용 |
| --- | ---: | --- | --- |
| `workbench.spec.ts` | 6 | PASS | 기존 스모크(헤더·패널·테마·CSV·좁은 화면) |
| `workbench-xlsx.spec.ts` | 6 | PASS | XLSX 열기·편집·저장·재개방, DnD, 외부 요청 0 |
| `workbench-office.spec.ts` | 6 | PASS | PPTX/DOCX 엔진 연동, 무변경 바이트 동일 |
| `workbench-b2.spec.ts` | 14 | PASS | B2 고급 편집 |
| `workbench-b3.spec.ts` | 16 | PASS | B3 객체·보존·트랜잭션·배치·프리뷰 |
| **`wo-0004b-real-files.spec.ts`** | **30** | **PASS** | B401·B402: Golden XLSX 18종 열기, 객체 발견, 수식/매크로, PPTX 3종·DOCX 3종 프리뷰, **미리보기 ↔ 저장·재개방 일치** 3건 |
| **`wo-0004b-security.spec.ts`** | **18** | **PASS** | B409: 3형식 외부 요청 0건 / B410: 경계 13종 거부 + 원본 보존, 암호화 안내 문구, 오류 후 복구 |
| **`wo-0004b-responsive.spec.ts`** | **8** | **PASS** | B407: 1440×900·390×844 × 라이트/다크 가로 넘침 0px, 모바일 주요 흐름, 크롬 요소 경계 |
| **`wo-0004b-perf.spec.ts`** | **4** | **PASS** | B404·B406: 열기/Export 지연, 프레임 공백, 워커 on/off 비교 |

전체 107건은 파일별 단일 워커 실행에서 모두 통과했다. 병렬(기본 workers)로 한 번에 돌리면
무거운 파일 테스트가 겹쳐 시간 초과가 나므로, CI 설정(`workers: 1`)과 같은 조건을 쓴다.

### 5.1 신규 E2E가 잡은 UI 결함 2건 (수정 완료)

| 결함 | 발견 | 수정 |
| --- | --- | --- |
| 모바일 390px에서 문서 가로 넘침 69px (그리드 `auto` 열 + 툴바 그룹 비줄바꿈) | `wo-0004b-responsive` | `.app` 단일 열 `minmax(0,1fr)`, `.app > * { min-width:0 }`, ≤860 `.toolbar__group` 줄바꿈 |
| 모바일에서 명령 패널이 `display:none`으로 보이지 않음 | `wo-0004b-responsive` | ≤860 `.panel--command { display:flex }` |

### 5.2 신규 E2E·실기기 확인이 잡은 동작 결함 2건 (수정 완료)

| 결함 | 발견 | 수정 |
| --- | --- | --- |
| openpyxl 숫자 문자 참조(`&#48264;`)가 화면·모델에 그대로 남음 | 배포 후 라이브 화면 직접 확인 | `decodeXmlCharRefs()`를 `text`·`childText`·`attr`에 적용, 회귀 테스트 3+1건 |


| 결함 | 발견 | 수정 |
| --- | --- | --- |
| 셀 1개 편집 시 그 시트의 다른 셀 서식이 모델 기준 재계산되어 테두리가 사라지고 `styles.xml`에 xf 8개 추가 | `qa:preservation:b` 계측(03-styles) | 원본 `s` 보존(§엔지니어링 2.2) — 편집 후 styles.xml 바이트 동일 |

## 6. 보존 계측 (B408)

```
npm run qa:preservation:b
총계: 픽스처 18 · 파트 203 · 비대상 변경 0 · 유실 0 · 회귀 0 · 객체 유실 0 · 재개방 차이 0
```

| 검사 | 기준 | 결과 |
| --- | --- | --- |
| 무편집 export 파트 집합 | 원본과 동일 | 18/18 동일 |
| 무편집 파트 바이트 | 전부 동일 | **203/203** |
| 편집 후 유실 파트 | 0 | **0** |
| 편집 후 비대상 파트 변경 | 0 | **0** |
| 시트 기능(조건부·유효성·개체·표·그림·병합·autoFilter·definedNames) | 감소 0 | **0** |
| 객체 파트(차트·그림·표·customXml·매크로·externalLink·vml·theme) | 감소 0 | **0** |
| 재개방 모델 vs 재계산 편집 모델 | 차이 0 | **0** (36회 비교) |

증빙: `evidence/xlsx-preservation.json` (픽스처별 파트 목록·변경 파트·기능 카운트·재개방 결과).

## 7. 성능 (B404·B406)

- 엔진(Node) 측정: `evidence/perf-node.json` — 10픽스처 × 5회 중앙값(표는 엔지니어링 리포트 §3).
- 브라우저 측정: `evidence/perf-browser.json` — 2,000행 워커 경로 최대 프레임 공백 **16.7ms**,
  메인 스레드 경로 **100ms**(100ms 초과 프레임 1). 최초 워커 열기 210.8ms → 재열기 97.2ms.
- 측정 한계: 메모리는 `process.memoryUsage()`/CDP `JSHeapUsedSize`의 **전후 차이**(GC 미강제,
  피크 아님). 시간은 워크오프 1회 제외 5회 중앙값.

## 8. LibreOffice — NOT RUN

`which soffice`·`which libreoffice` 모두 결과 없음 → **NOT RUN**으로 기록한다.
대체 검증: Open XML SDK 36/36, 재개방 모델 차이 0(18종), 브라우저 실제 파일 E2E 29건.
증빙: `evidence/libreoffice-probe.json`.

## 9. 재현 절차

```bash
npm ci
npm run typecheck && npm test            # 488
npm run fixtures:xlsx                    # (선택) 픽스처 재생성 — 결정적
npm run qa:ooxml:b && npm run qa:ooxml   # 36/36 · 48+1
npm run qa:preservation:b                # 18종 보존 계측
npm run qa:perf:b                        # 엔진 성능
npm run build
npm run test:e2e                         # 107 (CI와 같이 workers=1)
```

Playwright가 시스템 라이브러리 부재로 뜨지 않는 Linux 컨테이너에서는 `LD_LIBRARY_PATH`에
Debian 라이브러리를 풀어 보충한다(CI는 `--with-deps`로 해결).
