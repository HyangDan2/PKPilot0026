# WO-0004B — Integration Report

**PKPilot0026 — Office Standalone R1.0** · Pickle B · 작성 2026-12-12
기준 `beta` **`b7dd229`** · 작업 브랜치 `feat/wo-0004-b` · 계약 **0.5.0 (변경 없음)**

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
| 배포 | `beta` 스쿼시 머지 → `deploy-pages` 자동 실행. 결과·HTTP 200·스크린샷은 §6. |

## 5. 저장소 위생

- `.gitignore`에 `tmp/` 추가(로컬 스크래치·오라클 임시 산출물).
- 픽스처는 결정적(재생성 시 MD5 18/18 동일)이라 리뷰에서 바이트 diff가 발생하지 않는다.
- 테스트 아티팩트(`test-results/`, `playwright-report/`)는 기존 규칙대로 제외.

## 6. 배포 결과

(머지 후 갱신 — beta SHA · PR 번호 · Pages URL · HTTP 상태 · 스크린샷 경로)
