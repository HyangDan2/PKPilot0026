# WO-0004B — Integration Report

**PKPilot0026 — Office Standalone R1.0** · Pickle B · 작성 2026-12-12
착수 `beta` **`b7dd229`** → 통합 `beta` **`103a2d9`**(WO-0006A 계약 **v1.0.0 rc-frozen**) · 작업 브랜치 `feat/wo-0004-b`

## 0. WO-0006A(계약 동결) 통합

- `origin/beta` `103a2d9`(PR #29 `27327f0` + PR #30 `103a2d9`) 위로 리베이스했고 **충돌 0건**.
- 계약은 `0.5.0 → 1.0.0`으로 동결됐지만 **비호환 변경 0건**이라 B 코드는 타입 import 그대로다.
  B가 버전 문자열을 쓰는 곳은 없다(워크벤치 표시는 WO 번호만).
- 리베이스 후 `npm ci` → `typecheck` 통과, 단위 **524/524**(beta 498 + B 26), E2E **107/107**.
- G04(§5)를 B 소유 `packages/xlsx/src/session.ts`에서 수정해 A의 인수 체크 `14/14 PASS`를 만들었다.
- `docs/release/*` 생성물과 `docs/engineering-a/**` 증빙은 **수정하지 않았다**(A 규칙 §3.3 준수).

## 1. Pickle A HANDOFF 반영 확인

### 1.1 `npm install` / lockfile 동기화 (A WO-0005A §2.3)

- `package-lock.json`은 `origin/beta`에 이미 `adapters/node` 워크스페이스를 포함하고 있었다
  (WO-0005A 스쿼시 `100bc9a`).
- `npm ci`/`npm install` 실행 후 `node_modules/@pkpilot0026/node-adapter` 링크 생성 확인.
- `git status` 변화 **없음** — lockfile 수정이 필요하지 않았다.

### 1.2 `DocumentValidation.stats.signatureParts` (A WO-0004A §2)

- 계약 필드는 그대로 있다. XLSX Golden 18종에는 `_xmlsignatures/` 파트가 없어 값이 비어 있다.
- 워크벤치 검사기에 "전자서명" 배지는 **추가하지 않았다** — A 핸드오프에서도 선택 사항이었고,
  XLSX 쪽에 서명 픽스처가 없다. 파트 보존 자체는 보장된다(비대상 파트 바이트 동일 203/203):
  서명 파트가 있는 문서를 열어도 `exportWorkbookPackage`는 그 파트를 다시 쓰지 않는다.

### 1.3 `INVALID_REQUEST` 입력 선검증 (A WO-0005A §2.2)

- 워크벤치 생성 경로(`createPresentation`/`createDocument`)는 계약 스키마에 맞는 값만 넘긴다.
- 신규 E2E에서 "새 PPTX/새 DOCX" 경로를 다시 확인했고(기존 스펙 포함 107/107) 오류 없음.
- 사용자 입력으로 생성 스펙을 만드는 UI는 아직 없다(생성은 고정 템플릿).

### 1.3.1 G04 — `changedParts` 누락 (WO-0006A §3.1)

- 수정: `#writeChangedParts()`가 호출 전후 파트 매니페스트 차이(`diffManifests`)를 반환하고,
  호출부의 누적 diff 폴백을 제거했다(§ENGINEERING §2.7).
- 결과: `xlsx-contract-report.ts` **14/14 PASS**, B 회귀 테스트 2건 추가.
- A 후속: `docs/release/RELEASE_MANIFEST.json`의 `gates[]` G04를 `PASS`로, `source.betaHead`를
  스쿼시 머지 SHA로 갱신하려면 `npx tsx docs/engineering-a/wo-0006/tools/build-release-docs.ts`를
  다시 돌려야 한다(생성물이라 B가 손대지 않았다).

### 1.3.2 G10 Desktop WebView — 여전히 PENDING_B

이 컨테이너에는 macOS(WebKit)와 Windows(WebView2)가 없다. Linux에서 Tauri WebView를 띄울 수
없으므로 **실행 증거를 만들지 못했다**. `HANDOFF_TO_A.md` §6에 필요한 절차(번들 4시나리오 +
`exportDigest` 비교)를 남겼고, WO-0006B에서 실기기 1회로 처리한다.

### 1.3.3 ExcelJS(`buffers@0.1.1`) 라이선스 정리 (WO-0006A §3.4)

B 소유 `packages/xlsx/src/exceljs` 경로는 **브라우저 번들에 들어가지 않는다**(워크벤치 alias는
`src/index.ts`만). Desktop/CLI에 ExcelJS 코덱을 싣기 전 `unzipper` 의존을 걷어내야 한다는
A 권고를 그대로 수용한다 — 이번 WO에서 배포물 구성은 바꾸지 않았다.

### 1.4 트랜잭션 id 문서 단위 / `typecheck` 체인 확장

- B 코드는 트랜잭션 id 형식에 의존하지 않는다. `tests/e2e`·단위 테스트 모두 통과.
- 루트 `typecheck`가 `adapters`·`cli`를 포함하도록 바뀐 상태 그대로 통과한다(§QA §3).

## 2. A 자산과의 경계 — 같은 방어선, 다른 위치

| 방어 | A (`packages/opc`) | B (`packages/xlsx/src/browser`) |
| --- | --- | --- |
| ZIP64 거부 | `inspectZipEntries` | `readZipDirectory` (EOCD locator·extra 0x0001·version≥45·0xFFFFFFFF) |
| 중복 엔트리 | `INVALID_PACKAGE` | 중앙 디렉터리에서 이름 집합 검사 → `INVALID_PACKAGE` |
| 경로 탈출 | `INVALID_PACKAGE` | 절대경로·드라이브·`..` 세그먼트 → `INVALID_PACKAGE` |
| ZIP 폭탄 | `DEFAULT_EXECUTION_LIMITS` | `ZipLimits`(엔트리 128MiB·총 512MiB·비율 200x) |
| XML 안전 | `scanXmlResources`(DOCTYPE/ENTITY·깊이·크기) | `validateXlsxStructure`의 DOCTYPE/ENTITY 스캔 |
| 암호화 | 열기 단계 거부 | CFB 시그니처 + `EncryptedPackage`/`EncryptionInfo` |
| 관계 정합성 | 패키지 검증 | 모든 `.rels` 내부 Target 존재 + 중복 Id |

두 구현은 서로의 파일을 수정하지 않고 **같은 정책**을 따른다. XLSX 세션(`XlsxDocument`,
`packages/xlsx/src/session.ts`)은 A의 `OoxmlPackage`를 쓰고, 브라우저 엔진 경로는 위 표의
B 방어선을 쓴다. **브라우저 엔진도 이제 같은 코드 집합(`INVALID_PACKAGE`/`LIMIT_EXCEEDED`/
`UNSUPPORTED_FEATURE`)으로 실패한다** — 런타임 패리티 관점에서 오류 의미가 일치한다.

## 3. 워크벤치 ↔ 엔진 통합

- XLSX 열기: `openWorkbook`(게이트) → `openWorkbookPackage`(`structure:false`로 중복 검사 생략).
  대형 파일은 워커에서 같은 두 함수를 실행하고, 결과 `WorkbookPackage`를 `Map`/`Uint8Array`
  평면 형태로 복원한다. 워커 실패 시 메인 스레드 폴백(기능 동일).
- XLSX 내보내기: `runCommand('export-xlsx')` — 패키지가 있으면 `exportWorkbookPackage`
  (증분, 재개방 자기검증 포함), 없으면 `exportWorkbook`(모델 전체 재작성). 워커 경로도 같은
  명령을 실행하므로 결과 구조(`CommandResult`·`artifacts`)가 동일하다.
- PPTX/DOCX: `openOfficeDocument`/`OfficeDocument` 어댑터 경로는 바꾸지 않았다. 이번 WO는
  프리뷰/저장 일관성을 E2E로 확인만 했다.
- 계약 표면 변화 없음 → CLI·MCP·Node 어댑터의 호출 방식 변화 없음.

## 4. CI · 배포

| 항목 | 상태 |
| --- | --- |
| CI 워크플로 | 변경하지 않았다. `npm test`·`npm run test:e2e`가 새 테스트를 자동 포함한다(107 E2E). |
| `qa:ooxml:b` | **CI 미포함** — 워크플로 파일 수정 권한이 없다(A HANDOFF §7과 같은 제약). 로컬 게이트 + 증빙으로 남겼다. |
| WO-0006A `run-release-qa.mjs` | A 인수 체크리스트용. B는 항목별 명령(typecheck·test·build·E2E·G04)을 개별 실행해 통과를 확인했다. |
| 배포 | `beta` 스쿼시 머지 → `deploy-pages` 자동 실행. 결과·HTTP 200·스크린샷은 §6. |

## 5. 저장소 위생

- `.gitignore`에 `tmp/` 추가(로컬 스크래치·오라클 임시 산출물).
- 픽스처는 결정적(재생성 시 MD5 18/18 동일)이라 리뷰에서 바이트 diff가 발생하지 않는다.
- 테스트 아티팩트(`test-results/`, `playwright-report/`)는 기존 규칙대로 제외.

## 6. 배포 결과 (최종)

| 항목 | 값 |
| --- | --- |
| PR #31 (Gate B4) | `https://github.com/HyangDan2/PKPilot0026/pull/31` → 스쿼시 **`1d2a800`** |
| PR #32 (문자 참조 결함) | `https://github.com/HyangDan2/PKPilot0026/pull/32` → 스쿼시 **`469c814`** |
| 최종 `beta` HEAD | **`469c814`** |
| CI | Node 20·24 typecheck·test·build **pass**, Playwright smoke **pass**, schema oracle **pass** |
| Pages 배포 | `Deploy Workbench (GitHub Pages)` run **48858116787** — build·deploy success |
| 라이브 URL | `https://hyangdan2.github.io/PKPilot0026/` — **HTTP 200** (`index-e4xq9uUO.js`) |
| 라이브 확인 | 헤더 `WO-0004B` 표시 · `14-large-2000.xlsx` 열기(68.2KB, 1,534ms, **워커**·패키지 보존 모드) · 헤더 셀이 `번호/항목/수량/단가/금액/비고`로 표시(문자 참조 디코딩 확인) |
| 스크린샷 | `downloads/pkpilot0026_wo0004b_workbench.png` |

라이브 확인은 별도 Chrome(원격 세션)으로 실제 배포 페이지에서 수행했다. 첫 배포(#31)에서
`&#48264;` 표시 결함을 발견해 #32로 수정·재배포했고, 최종 배포본에서 한글이 정상 표시되는 것을
확인했다(§ENGINEERING §2.10).
