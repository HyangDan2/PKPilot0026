# WO-0006A — QA REPORT

**PKPilot0026 — Office Standalone** · Core & Document Engineering / Pickle A
기준 `origin/beta` = **`13ec086`** (B WO-0004B — XC-07 수정 `469c814` 포함) · 계약 **v1.0.0 (rc-frozen)**
G04 재판정 **2026-12-12** · PR 번호·스쿼시 머지 SHA는 [`evidence/final-sha.json`](./evidence/final-sha.json)과 `RELEASE_MANIFEST.json` `source{}`에 있다.
이 문서의 수치는 `beta` `13ec086` 위에서 재실행한 회귀(`evidence/regression.json`)와 같다.

## 1. 실행 결과

| 검사 | 명령 | 결과 |
| --- | --- | --- |
| 단위·통합 | `npm test` | **527/527 PASS** (47파일 — WO-0006A 34건 + B WO-0004B 추가분) |
| 타입 | `npm run typecheck` | **PASS** |
| 빌드 | `npm run build` | **PASS** |
| 브라우저 E2E | `npm run test:e2e` | **108/108 PASS** |
| 보존 계측 | `npm run qa:preservation` | **35/35** — No-op 바이트 100%, 비대상 파트 변경 0 |
| OOXML 오라클 | `npm run qa:ooxml` | **긍정 48 + 부정 1 PASS** |
| 런타임 패리티 | `npm run qa:parity` | **4런타임 × 4시나리오, 차이 0** |
| G04 XLSX 계약 | `tsx tools/xlsx-contract-report.ts` | **14/14 PASS** (B 수정 후 전건) |
| OSS 라이선스 | `node tools/oss-license-report.mjs` | **웹 차단 0** (Node 전용 미확인 1) |

전체 실행 기록(소요 시간·종료 코드·출력 tail): [`evidence/regression.json`](./evidence/regression.json).
한 번에 재실행: `node docs/engineering-a/wo-0006/tools/run-release-qa.mjs`.

## 2. 신규 테스트 인벤토리 (34건)

`tests/core/gate-a6.test.ts` — Gate A6. 영역별 건수:

| 영역 | 건수 | 확인 내용 |
| --- | ---: | --- |
| A604 계약 동결 | 3 | 버전 1.0.0·동결 기록 일치, 동결 영역 10개·정본 소스, 오류 계약 11·적합성 13 유지 |
| A601/A602 인벤토리 | 4 | 77함수 중복 0·접두 규칙, manifest 자체 검증·digest 재계산 일치, 스키마 물질화·outputKind, CAPABILITY_MATRIX가 77함수·오류 코드를 담음 |
| G01 독립 실행 | 2 | 바이트만으로 open→inspect→execute→export, 같은 바이트 = 같은 리비전 |
| G02/G03 왕복 | 2 | 생성→편집→export→재열기(텍스트 유지·구조 검증), changedParts = 실제 diff |
| G04 XLSX 계약 | 2 | 14검사 전건 PASS(WO-0004B 수정 후 — 예외 없음), `xlsxEngine` OfficeEngine 표면 |
| G05/G07 보존·무결성 | 4 | No-op 원본 바이트, changedParts 밖 바이트 동일·관계 오류 0, 매크로 식별, 보존 계측 35/35 |
| G06 트랜잭션 | 3 | abort 복원·commit 리비전, STALE_REVISION, undo/redo 바이트 복원 |
| A610 배치 교정 | 3 | `part`에서 추가 2건 커밋, 같은 인덱스 삭제는 충돌, 기본값 `object`·results 순서 |
| G08 패리티 증거 | 1 | 4런타임 × 4시나리오, 차이 0, Node 빌트인 0 |
| G11 보안 | 3 | 비정상 9종 구조화 오류, 빈/무작위/잘린 입력, 실패 무변경 |
| G12 라이선스 | 2 | 웹 의존성 퍼미시브·차단 0·정적 번들 OSS 퍼미시브, 보고서 문장 |
| G14/G15 문서·매니페스트 | 5 | 5종+3종 존재, 매니페스트 수치·digest 일치, G01~G15·문서 해시 일치, SHA 자리, API/CLOSURE 절 |

> 보조 모듈 `tests/support/xlsx-contract.ts`(XC-01~XC-14)는 테스트와 증빙 생성기가 **같은 코드**를
> 쓰게 해 숫자가 갈라지지 않도록 했다. WO-0004A의 `tests/support/preservation.ts`와 같은 패턴이다.

## 3. Gate A6 매트릭스

| Gate | 요구 | 실측 | 판정 |
| --- | --- | --- | :---: |
| G01 | Common Engine 독립 실행 | 바이트 입출력만으로 왕복, DOM/fs 참조 0 | **PASS** |
| G02 | PPTX 생성·조회·편집·저장 | 생성 1장 + 런 편집 + 재열기 | **PASS** |
| G03 | DOCX 생성·조회·편집·저장 | 생성 2문단 + 문단 편집 + 재열기 | **PASS** |
| G04 | B XLSX 계약 호환 | 14검사 14 PASS (XC-07 B 수정 후) | **PASS** |
| G05 | Document Preservation | No-op 100%, 비대상 변경 0, 손실 0 | **PASS** |
| G06 | Transaction / Revision | abort 복원·commit 주소 일치·stale 거부 | **PASS** |
| G07 | Package Integrity | 재열기 구조 검증, 관계·타입 오류 0 | **PASS** |
| G08 | Browser/Node Parity | 16비교 차이 0 | **PASS** |
| G09 | Static Workbench | E2E 108/108 | **PASS** |
| G10 | Desktop WebView | 실행 불가(절차 인계) | **PENDING_B** |
| G11 | Security / Invalid Input | 비정상 9종 거부·실패 무변경 | **PASS** |
| G12 | OSS License | 웹 34개 퍼미시브, 차단 0 | **PASS** |
| G13 | Full Regression | 527 + 108 + 35 + 48+1 + 16 | **PASS** |
| G14 | API/Capability/Release Docs | 5종 + 3종, 매니페스트 정합 | **PASS** |
| G15 | Final SHA·B 인수 | 매니페스트 `source{}` + HANDOFF | **PASS** |

## 4. G04 실측 (XLSX 계약)

| 검사 | 내용 | 결과 |
| --- | --- | :---: |
| XC-01 | `OfficeEngine`(format·contractVersion·open) | PASS |
| XC-02 | `DocumentSession`+`XlsxEngineSurface` 메서드 | PASS |
| XC-03 | PartInventoryEntry·ObjectSummary 모양 | PASS |
| XC-04 | 리비전 = export 콘텐츠 주소 | PASS |
| XC-05 | `xlsx.sheet.list` 봉투 | PASS |
| XC-06 | `readUsedRange` RangeView·CellValue | PASS |
| XC-07 | `setCellValue` changedParts 완전성 | PASS — reported 4 = 실제 4, 누락 0 |
| XC-08 | `TARGET_NOT_FOUND`·실패 무변경 | PASS |
| XC-09 | `STALE_REVISION` | PASS |
| XC-10 | `PartStore` 목록·digest·직렬화 | PASS |
| XC-11 | `preservedParts` 보고·바이트 동일 | PASS |
| XC-12 | Capability·Unsupported 보고 | PASS |
| XC-13 | `CommandResult` 필드 집합 | PASS |
| XC-14 | 함수 카탈로그 접두·중복 | PASS |

관측값(픽스처 `fixtures/xlsx/advanced-workbook.xlsx`, 19파트·3시트): 편집 후 export
`sha256:74fbeaadd0c5:9674`, reported 4파트 = 실제 4파트, 누락 0 (`[Content_Types].xml`이 포함됐다).
B가 WO-0004B에서 `packages/xlsx/src/session.ts`의 `#writeChangedParts()`를 쓰기 전후 파트 매니페스트
diff 기반으로 바꾸며 종료됐다(B 회귀 `packages/xlsx/test/g04-changed-parts.test.ts` 2건).
원문: [`evidence/xlsx-contract.json`](./evidence/xlsx-contract.json).

## 5. G12 실측 (OSS 라이선스)

| 채널 | 패키지 | permissive | 기타 |
| --- | ---: | ---: | --- |
| 웹 배포물 경로 | 34 | 34 | 0 |
| Node 전용(ExcelJS 코덱) | 166 | 165 | 미확인 1 (`buffers@0.1.1`) |

정적 Workbench 소스맵 11개가 가리키는 OSS 14종: `@nodable/entities`·`anynum`·`docx`·
`fast-xml-parser`·`fflate`·`is-unsafe`·`jszip`·`path-expression-matcher`·`pptxgenjs`·`react`·
`react-dom`·`scheduler`·`strnum`·`xml-naming` — 전부 퍼미시브. `exceljs`·`unzipper` 없음.

## 6. PO UAT 시나리오 (정적 Workbench)

1. https://hyangdan2.github.io/PKPilot0026/ 접속 → PPTX 업로드 → 슬라이드 3의 텍스트 수정 → 내보내기 →
   PowerPoint에서 열어 **미수정 슬라이드·이미지·차트가 그대로**인지 확인.
2. DOCX 업로드 → 문단 수정 → 내보내기 → Word에서 머리글·표·이미지 확인.
3. XLSX 업로드 → 셀 편집 → 내보내기 → Excel에서 다른 시트·차트·조건부 서식 확인.
4. 같은 작업을 데스크톱 앱(B 패키징)에서 반복 — G10.

## 7. 재현 환경

| 항목 | 값 |
| --- | --- |
| Node | 22.14.0 (CI는 20·24 매트릭스) |
| OS | Linux x64 |
| 브라우저 | Playwright Chromium 1259 (headless shell) — `LD_LIBRARY_PATH=/workspace/tmp/pwlibs`(NSS·NSPR·ALSA 등) 필요 |
| 픽스처 | PPTX 18 · DOCX 17 · XLSX 4 · 비정상 9 (`fixtures/GOLDEN_INVENTORY.md`) |

## 8. QA 정책 준수 (Supervisor Lean)

- **중복 QA 금지**: WO-0004A 보존 계측·WO-0005A 패리티 증거를 재사용하고, 영향 범위(G04·계약 동결·
  릴리스 문서)만 새로 쟀다.
- **실패 숨김 없음**: G04 XC-07은 WO-0006A 당시 PASS로 바꾸지 않고 `PENDING_B`로 남겼다. B가 WO-0004B에서
  고친 뒤(WО-0006A 후속) 증빙을 재생성해 **14/14 PASS**를 확인했고, 테스트의 "허용되는 유일한 결함"
  예외를 걷어냈다 — 이제 한 건만 실패해도 G04 테스트가 깨진다.
- **Mock으로 대체하지 않음**: 모든 검사가 실제 `.pptx`/`.docx`/`.xlsx` 픽스처 바이트를 쓴다.
- **미검증은 NOT RUN/UNVERIFIED**: G10, 대용량 문서, PO 실기기 UAT.
