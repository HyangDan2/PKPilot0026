# WO-0004A — ENGINEERING REPORT

**PKPilot0026 — Office Standalone** · Core & Document Engineering / Pickle A
작성 2026-12-12 · 분기 기준 `origin/beta` = `a725e80` (WO-0003A 머지 완료)
범위: **WO-0004A — Document Fidelity & Reliability (A401~A409, Gate A4)**

## 1. 요약

| 항목 | 결과 |
| --- | --- |
| 골든 픽스처 | **PPTX 16종 + DOCX 15종** (`fixtures/{pptx,docx}/golden/`), 기존 문서 4종과 합쳐 35종 계측 |
| 비정상 픽스처 | **9종** (`fixtures/corrupt/`) — 잘린 ZIP·콘텐츠 타입 누락·깨진 XML·dangling/중복 관계·ZIP Slip·XXE·ZIP Bomb·암호화 스텁 |
| 보존 계측 | 35종 · 1301파트 · **No-op 바이트 보존 35/35 · 재열기 35/35 · 비대상 파트 변경 0 · 비대상 바이트 동일률 100.00%** |
| Open XML SDK | `ooxml-validate@0.0.5` — **71파일**(픽스처 35 + 편집 산출물 35 + 부정 통제 1) · 70 valid · 부정 통제만 invalid |
| 단위 테스트 | **430/430 PASS** (40파일) — WO-0004A 신규 **35건** (하드닝 25 + Gate A4 10) |
| typecheck / build / E2E | **PASS** / **PASS** / **Playwright 32/32 PASS** |
| Gate A4 | **PASS** (미검증 항목은 §7에 UNVERIFIED로 분리) |

핵심 결론: **보존 편집 경로에서 데이터 손실 결함 1건(각주 참조 소실)을 찾아 수정했고**,
비정상 입력 9종이 전부 구조화 오류(`INVALID_PACKAGE`/`UNSUPPORTED_FEATURE`/`LIMIT_EXCEEDED`)로
끝나며, 실패 시 문서는 바이트 동일하게 유지된다. ZIP Bomb은 **전개 전** 중앙 디렉터리
선언 크기로 차단한다.

## 2. A401 — OOXML Package Integrity

### 2.1 검증 경로

| 계층 | 검사 | 위치 |
| --- | --- | --- |
| ZIP 컨테이너 | 중앙 디렉터리 파싱, 엔트리 수·전개 크기·중복 이름·경로 탈출 | `opc/src/zip.ts` `readZipDirectory` / `inspectZipEntries` |
| OPC 관계 | dangling target, 중복 `rId`, 콘텐츠 타입 누락, 고아 Override | `opc/src/package.ts` `validatePackage` |
| XML | well-formedness + **DOCTYPE/ENTITY·깊이·요소 수·크기** | `opc/src/xml.ts` `scanXmlResources` |
| 스키마 | Open XML SDK 3.5.1 전수 검증 | `docs/engineering-a/wo-0004/tools/validate-ooxml.ts` |

### 2.2 새 방어선 — ZIP 사전 검사 (A407)

`unzipSync`는 호출 즉시 전개하므로 기존 검사는 "전개한 뒤 한도 확인"이었다. 이제
**전개 전에** 중앙 디렉터리만 읽어 다음을 거부한다.

- 엔트리 수 `maxParts`(기본 4096) 초과 → `LIMIT_EXCEEDED`
- 선언된 전개 총량 `maxTotalBytes`(512MB), 단일 파트 `maxPartBytes`(64MB) 초과 → `LIMIT_EXCEEDED`
- 중복 엔트리 이름 → `INVALID_PACKAGE` (덮어쓰기로 파트를 바꿔치기하는 공격 차단)
- `../`, 절대 경로, 드라이브 문자, NUL, 역슬래시 → `INVALID_PACKAGE` (기존 규칙을 전개 전으로 이동)
- 중앙 디렉터리(EOCD)가 없는 입력 → `INVALID_PACKAGE` (잘린 ZIP)

ZIP64는 현재 명시적으로 거부한다(§7 한계). 선언 크기를 알 수 없는 경우 전개 후에도
`OoxmlPackage.open`이 실제 파트 크기로 한도를 다시 본다(이중 검사).

### 2.3 새 방어선 — XML 리소스 한도 (A407)

`scanXmlResources(xml)`는 파트를 읽기 전에 다음 위반을 돌려준다.

| 종류 | 규칙 | 이유 |
| --- | --- | --- |
| `doctype` | `<!DOCTYPE` 금지 | OOXML은 DTD를 쓰지 않는다. XXE·엔티티 확장의 입구 |
| `entity` | `<!ENTITY` 금지 | billion laughs / 외부 리소스 |
| `size` | 파트 64MB(문자) 초과 | 폭주 파트 |
| `depth` | 중첩 256 초과 | 재귀 파서 스택 고갈 |
| `elements` | 요소 100만 개 초과 | 구조 폭주 |

위반은 `validatePackage`에서 `UNSAFE_XML ...` 오류로 승격되어 `INVALID_PACKAGE`가 된다.
실제 픽스처 35종의 모든 XML 파트는 기본 한도를 통과한다(테스트로 고정).

## 3. A402 — 미수정 Package Part 보존

### 3.1 No-op Export

`DocumentKernel.exportBytes()`는 변경이 없으면 **baseline 바이트를 그대로** 돌려준다.
35종 전부에서 `export()` 결과가 원본과 바이트 동일함을 확인했다(No-op 100%).

### 3.2 수정 Export

편집은 대상 런/문단 **내부 구간만** 바꾸고, 저장은 파트 맵에서 결정론적으로 재패키징한다.
계측은 엔진의 `changedParts` 보고를 믿지 않고 **원본·산출물 파트 SHA-256**을 직접 비교한다.

| 지표 | 값 |
| --- | --- |
| 계측 픽스처 | 35종 (PPTX 18 · DOCX 17) |
| 계측 파트 | 1,301 |
| 비대상 파트 변경 | **0** |
| 비대상 파트 바이트 동일률 | **100.00%** |
| 파트 추가/삭제(단순 텍스트 편집) | 0 / 0 |
| 재열기 객체 수 변화 | 0 |

## 4. A403 / A404 — Font · Theme · Style · Chart · Embedded 보존

편집(텍스트 1건) 전후로 다음 그룹의 파트 바이트 동일성을 계측한다.

| 그룹 | 대상 | 결과 |
| --- | --- | --- |
| Theme | `ppt/theme/*.xml`, `word/theme/*.xml` | 전 픽스처 보존 |
| Style | `word/styles.xml`, `stylesWithEffects.xml` | 전 픽스처 보존 |
| Font | `ppt/fontTable.xml`, `word/fontTable.xml`(있으면) | 전 픽스처 보존 |
| Chart | `ppt/charts/*.xml` (4종 픽스처 + 복합 2종) | **6개 파트 전부 보존** |
| Embedded | `ppt/embeddings/*`, `word/embeddings/*` | **6개 파트 전부 보존** |
| Media | `ppt/media/*`, `word/media/*` | 전 픽스처 보존(이미지 손실 0) |

차트는 시리즈 캐시만 갱신하는 경로(`pptx.chart.setSeries`)와 임베디드 워크북을 분리해
다룬다(WO-0003A). 이번 계측은 **다른 편집이 차트·임베디드·테마를 건드리지 않는지**를 고정한다.

## 5. A405 — Transaction Rollback 강화

- 실패한 명령 3종(없는 슬라이드/런, 빈 검색어, 없는 도형) 뒤 `export()`가 원본과 바이트 동일.
- `transaction.begin` → `apply`(노트 편집) → `abort` 뒤 파트 매니페스트가 시작 상태와 동일하고
  `export()`가 원본 바이트와 동일.
- 기존 WO-0003A 테스트(스테이징·커밋·abort·STALE_REVISION·Undo/Redo) 전부 통과.

## 6. A406~A408 — 손상·미지원·보안

### 6.1 손상 문서 (A406)

| 입력 | 결과 |
| --- | --- |
| 잘린 ZIP | `INVALID_PACKAGE` — "중앙 디렉터리(EOCD)가 없다" |
| `[Content_Types].xml` 누락 | `INVALID_PACKAGE` |
| 닫는 태그 손상 | `INVALID_PACKAGE` — `MALFORMED_XML` |
| 관계 대상 파트 삭제 | `INVALID_PACKAGE` — `DANGLING_RELATIONSHIP` |
| `rId` 중복 | `INVALID_PACKAGE` — `DUPLICATE_RELATIONSHIP_ID` |
| `../evil.xml` 엔트리 | `INVALID_PACKAGE` — 안전하지 않은 엔트리 이름 |
| XXE(`DOCTYPE`+외부 엔티티) | `INVALID_PACKAGE` — `UNSAFE_XML doctype` |

거부 경로는 파일을 쓰지 않는다(테스트에서 입력 버퍼 불변 확인). 손상 문서를 "정상 처리"로
보고하는 경로는 없다.

### 6.2 미지원 기능 · 위험 식별 (A408)

| 위험 | 동작 |
| --- | --- |
| 매크로(`vbaProject.bin`) | 식별만(`stats.macroParts`), 실행 없음, 편집 후에도 바이트 보존 |
| 전자서명(`_xmlsignatures/`) | 식별만(`stats.signatureParts` 신설), 편집 시 건드리지 않음 |
| 외부 관계(`TargetMode="External"`) | 개수만 보고(`stats.externalRelationships`), 자동 다운로드 없음 |
| 암호화 OOXML(`EncryptedPackage`/`EncryptionInfo`) | **열기 단계에서 `UNSUPPORTED_FEATURE`로 거부** |

**계약 변경 1건**: 이전에는 암호화 컨테이너를 열고 `unsupported`에 `action: 'blocked'`로
보고했다. 보존 편집이 불가능한 입력에 세션을 주면 호출자가 "열림 = 처리 가능"으로 오해할 수
있어(False Success), 열기를 거부하도록 바꿨다. 워크벤치는 이미 열기 예외를 잡아 오류
배너로 표시한다(`App.tsx` openFile try/catch). `packages/pptx/test/integrity.test.ts`의 해당
단언도 새 계약으로 갱신했다.

### 6.3 편집 중 발견한 실제 결함 — 각주 참조 소실

골든 `07-footnotes.docx`를 계측하면서, 각주 참조(`w:footnoteReference`)가 들어 있는 문단을
`docx.paragraph.setText`로 통째 교체하면 **각주 참조가 사라지고 각주 파트와의 연결이 끊기는**
것을 확인했다(객체 12 → 11).

수정: `opc/src/docx-xml.ts`의 `hasRichContent` 판정에 `w:footnoteReference`,
`w:endnoteReference`, `w:commentReference`, `w:instrText`, `w:sym`을 추가했다. 이제 이런
문단은 `UNSUPPORTED_FEATURE`로 거부되고 문서는 그대로다. 계측 하네스는 거부된 문단을
건너뛰고 편집 가능한 다음 문단으로 진행한다(`skippedTargets`로 기록).

이것이 WO-0004A의 목적 그대로다: **지원하지 않는 객체를 편집 과정에서 제거하지 않는다**
(Document Preservation Policy 3항). 런 단위 편집(`docx.text.set`)은 해당 런만 바꾸므로
각주 문단에서도 안전하다.

## 7. 한계와 UNVERIFIED

| 항목 | 상태 | 설명 |
| --- | --- | --- |
| 실제 Microsoft Office 저장 문서 | **부분 UNVERIFIED** | 픽스처는 python-pptx 1.0.2 / python-docx 1.2.0이 저작한 OOXML이다. MS Office가 저장한 실문서·IRM/암호 설정 문서는 저장소에 없다. 스키마는 SDK로 검증했지만 "Office가 저장한 문서"의 고유 파트 조합은 미검증 |
| ZIP Bomb 사전 차단의 완전성 | **부분** | 방어는 ZIP이 선언한 전개 크기에 의존한다. 악의적으로 크기를 거짓 선언하면 `unzipSync`가 먼저 전개한다(전개 후 한도 검사로 거부). 스트리밍 전개 상한은 후속 과제 |
| ZIP64 | 미지원(명시 거부) | `readZipDirectory`가 ZIP64 표식을 만나면 `INVALID_PACKAGE`. 4GB 초과 파트는 열지 않는다 |
| 전자서명 검증 | 미구현(식별만) | 서명 유효성 검증·재서명은 범위 밖. 편집 시 서명이 무효가 된다는 사실만 식별 |
| 매크로 내용 분석 | 미구현 | 파트 존재만 식별하고 VBA는 파싱·실행하지 않는다 |
| 암호화 OOXML | 열기 거부 | 실제 암호화 파일은 CFB 컨테이너라 ZIP 단계에서 거부된다. 스텁 픽스처로 계약만 고정 |
| macOS/Windows Excel·PowerPoint 실기기 재열기 | **UNVERIFIED** | 브라우저·Node·Open XML SDK 검증만 수행. 실기기 앱 재열기는 PO UAT 항목 |

## 8. 구현 파일

| 파일 | 변경 |
| --- | --- |
| `packages/opc/src/zip.ts` | `readZipDirectory`, `inspectZipEntries` 추가 · `unzipParts/unzipMap`에 한도 인자 |
| `packages/opc/src/xml.ts` | `scanXmlResources`, `DEFAULT_XML_RESOURCE_LIMITS` 추가 |
| `packages/opc/src/package.ts` | 한도 전달 · `UNSAFE_XML` 오류 · `stats.signatureParts` |
| `packages/opc/src/docx-xml.ts` | `hasRichContent`에 각주·미주·주석·필드 텍스트·기호 추가 |
| `packages/contracts/src/engine.ts` | `DocumentValidation.stats.signatureParts` |
| `packages/pptx/src/document.ts` | 암호화 패키지 열기 거부 |
| `packages/docx/src/document.ts` | 암호화 패키지 열기 거부 |
| `tests/support/preservation.ts` | 보존 계측 하네스(게이트·증빙 공용) |
| `tests/core/hardening.test.ts` | A406~A408 방어 25건 |
| `tests/core/gate-a4.test.ts` | Gate A4 10건 |
| `scripts/build-golden-fixtures.py` | 골든·비정상 픽스처 생성기 |
| `docs/engineering-a/wo-0004/tools/preservation-metrics.ts` | 보존 증빙 JSON 생성 |
| `docs/engineering-a/wo-0004/tools/validate-ooxml.ts` | SDK 전수 검증 |
| `package.json` | `fixtures:golden`·`qa:preservation`·`qa:ooxml:a` 스크립트 |

> CI 워크플로(`ooxml-nightly.yml`)에 `fixtures-a` 잡을 준비했지만, 이 저장소의 GitHub App에
> `workflows` 권한이 없어 **PR에 포함하지 못했다**. 붙여넣을 블록은 `HANDOFF_TO_B.md` §7에
> 있다. 스크립트 자체는 로컬·CI 어디서든 실행된다.

## 9. Gate A4 판정

| 필수 품질 목표 | 목표 | 실측 | 판정 |
| --- | --- | --- | --- |
| Required Command Tests | 100% PASS | 430/430 | **PASS** |
| Supported Fixture Reopen | 100% | 35/35 | **PASS** |
| No-op Original Byte Preservation | 100% | 35/35 | **PASS** |
| Unrelated Part Changes | 0 | 0 | **PASS** |
| Relationship Errors | 0 | 0 | **PASS** |
| Data Loss | 0 | 0 (각주 결함 수정 후) | **PASS** |
| Image Loss | 0 | 0 | **PASS** |
| False Success | 0 | 0 | **PASS** |

**Gate A4 PASS.** WO-0005A(Runtime Parity & Headless Execution) 진입 가능.
