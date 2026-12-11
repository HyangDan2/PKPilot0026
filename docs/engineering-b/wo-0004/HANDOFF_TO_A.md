# WO-0004B — HANDOFF TO PICKLE A

**PKPilot0026 — Office Standalone R1.0** · Pickle B → Pickle A
작성 2026-12-12 · 착수 `beta` `b7dd229` → **`beta` `103a2d9`(WO-0006A 계약 v1.0.0) 위로 리베이스 완료** · 브랜치 `feat/wo-0004-b`

A 소유 영역(`packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/{mcp,node}`)은
수정하지 않았다. 이 문서는 **A가 알아야 할 동작 변화·재사용 자산·개선 요청**만 모은다.

## 0. WO-0006A 인계 항목 처리 결과

| 항목 | 상태 | B가 한 일 |
| --- | --- | --- |
| §3.1 G04 `changedParts` 누락 | **수정 완료** | `packages/xlsx/src/session.ts` — 호출 전후 파트 매니페스트 diff를 changedParts의 원천으로. `xlsx-contract-report.ts` **14/14 PASS**. 회귀 테스트 2건 추가 |
| §3.2 G10 Desktop WebView | **PENDING_B (환경 차단)** | 이 컨테이너에는 macOS WebKit·Windows WebView2가 없다. 증거를 만들지 못했고 WO-0006B에서 실기기 1회로 처리해야 한다(§6.3) |
| §3.3 `docs/release` 공유 규칙 | 준수 | 생성물·A 증빙을 수정하지 않았다. `xlsx-contract.json`도 재생성 후 되돌렸다(A가 갱신) |
| §3.4 ExcelJS `buffers@0.1.1` | 수용 | 브라우저 번들에 포함되지 않음을 확인. Desktop/CLI에 ExcelJS를 싣기 전 `unzipper` 제거 조건에 동의 |
| §2 `conflictScope:'object'` | 변경 없음 | 워크벤치 배치 탭은 계속 `'object'`를 보낸다. A 수정 후 E2E(배치 3건 포함 107) 통과 |
| §2.4 `results[i] = operations[i]` | 유지 | B는 순서 매핑 가정을 그대로 쓴다 |
| §2.5 XLSX 트랜잭션 범위 밖 | 유지 | B 스냅샷 히스토리(깊이 100) 그대로 |

**A가 해 주면 좋은 후속**: `npx tsx docs/engineering-a/wo-0006/tools/build-release-docs.ts`를 다시 돌려 `RELEASE_MANIFEST.json`의 G04를 `PASS`로, `source.betaHead`를 B 스쿼시 머지 SHA로
갱신해 달라. `docs/engineering-a/wo-0006/evidence/xlsx-contract.json`도 재생성 대상이다(현재
B 브랜치의 코드로 14/14 PASS가 나온다).

## 1. XLSX 열기 오류 코드가 계약 코드로 정규화됐다 (동작 변화)

`packages/xlsx/src/browser/engine.ts`의 `WorkbookOpenError.code`:

| 이전 | 이후 |
| --- | --- |
| `not-zip` | `INVALID_PACKAGE` |
| `not-opc` | `INVALID_PACKAGE` |
| `read-failed` | `INVALID_PACKAGE` |
| — | `LIMIT_EXCEEDED` (ZIP 폭탄·한도 초과) |
| — | `UNSUPPORTED_FEATURE` (암호화 OOXML·암호화 ZIP 엔트리) |
| `extension-mismatch` | 그대로 |

- `XlsxDocument.open`(세션)도 내부에서 `readXlsxSync` → `assertXlsx`를 타므로 **같은 게이트를
  통과해야 열린다**(관계 대상 존재·DOCTYPE·암호화 파트). 계약 `ErrorCode`와 이름이 같아
  A의 CLI/어댑터가 코드 문자열로 분기해도 의미가 통한다.
- A의 `qa:ooxml` 부정 통제는 여전히 invalid로 잡힌다(오라클에 Golden 36건을 추가했다).

## 2. B가 만든 재사용 자산

| 자산 | 위치 | A가 쓸 수 있는 곳 |
| --- | --- | --- |
| `readZipDirectory(bytes, limits)` | `packages/xlsx/src/browser/zip.ts` | 전개 없이 엔트리 이름·압축/전개 크기·플래그. ZIP64/중복/탈출/한도 판정 포함 |
| `validateXlsxStructure(archive, mainPart, probe)` | `packages/xlsx/src/browser/detect.ts` | OPC 관계 정합성·DOCTYPE·암호화 파트 검사 |
| `PreservedSheetData.cellStyleAttributes` | `packages/xlsx/src/browser/writer.ts` | 모델 밖 서식(테두리 등)을 잃지 않는 시트 재작성 |
| `baseStyleMap`/`unchangedStyleCells` | `packages/xlsx/src/browser/package.ts` | 서식 지문 비교로 "원본 s 유지" 판정 |
| Golden XLSX 18종 + 경계 13종 | `fixtures/xlsx/{golden,corrupt}/` | 다른 포맷 계측 하네스의 픽스처 참고 |
| 성능/보존 하네스 | `docs/engineering-b/wo-0004/tools/` | 계측 패턴(중앙값·워크오프·파트 diff·재개방 비교) |

`readZipDirectory`·`validateXlsxStructure`는 **xlsx 패키지 안**에 있다(공용화는 A 판단).
A의 `inspectZipEntries`와 판정 규칙이 같으므로, 공용 모듈로 올릴 경우 B 테스트
(`packages/xlsx/test/b410-security.test.ts`)를 그대로 회귀 게이트로 쓸 수 있다.

## 3. 서식 보존 수법 (session 경로에도 권장)

모델이 표현하지 않는 셀 서식(테두리·보호)은 시트를 다시 쓸 때 사라진다. B는
"열 때의 서식 JSON == 현재 서식 JSON"인 셀은 **원본 `s="N"`을 그대로 다시 쓰는** 방식으로
해결했다. `XlsxDocument`의 `writeXlsxParts` 전체 재작성 경로(모델 모드 저장)에는 아직 이
장치가 없다 — 세션에서도 같은 보존이 필요하면 `patchWorksheetXml(..., { keepOriginalStyle })`
경로를 쓰거나 같은 판정을 이식하면 된다.

## 4. DOCX 성능 — 개선 후보 (측정값 제공)

Node, 5회 중앙값(워크오프 1회 제외):

| 픽스처 | 바이트 | open | `inspect()` | 런 1개 편집 | export |
| --- | ---: | ---: | ---: | ---: | ---: |
| `docx/golden/01-minimal.docx` | 36,667 | **91.1ms** | **74.3ms** | **100.8ms** | 11.9ms |
| `docx/complex-report.docx` | 20,356 | 7.1ms | 9.2ms | 8.9ms | 0.9ms |
| `docx/golden/13-large-doc.docx` | 37,945 | **90.3ms** | **91.6ms** | **103.4ms** | 11.6ms |

문서 크기와 무관하게 90~100ms가 드는 구간이 있다(1문단 문서도 동일). 추정 원인은 열 때
스타일/테마 파트 파싱과 `inspect()`의 전체 런 순회다. 브라우저에서는 열기가 1회성이라
치명적이지 않지만, 배치·CLI에서 파일 수가 많으면 누적된다.

개선 후보: (a) `inspect()`의 런 인덱스를 지연 계산, (b) `styles.xml` 파싱 결과 캐시,
(c) 열기 시 파트 수준 지연 로딩. B는 측정만 했고 엔진은 건드리지 않았다
(`evidence/perf-node.json`).

## 5. Web Worker 호환성 — 엔진 순수성 유지 요청

B는 XLSX 열기/내보내기를 Web Worker로 옮겼다(`apps/workbench/src/lib/xlsx-worker.ts`).
워커는 엔진을 그대로 import하므로 **엔진이 DOM·전역 상태에 의존하지 않아야** 한다.

- 현재 `packages/xlsx`는 DOM 비의존이라 그대로 동작한다(`tests/core/purity.test.ts` 유지).
- A가 `pptx`/`docx`/`opc`에 런타임별 분기(예: `window`, `document`, Node 전용 API)를 넣으면
  워커·Node 패리티가 깨진다. 런타임 분기는 어댑터(`adapters/*`)에 두는 현재 구조를 유지해 달라.
- DOCX도 워커로 옮길 수 있는 상태인지 의견을 주면, B가 다음 WO에서 열기/내보내기를 옮길 수 있다.

## 6. 요청 사항

1. **CI 야간 워크플로에 `qa:ooxml:b` 추가** — B는 워크플로 파일 권한이 없다(A HANDOFF §7과 동일).
   `npm run qa:ooxml:b`는 36파일을 검증하고 `docs/engineering-b/wo-0004/evidence/ooxml-validation.json`을
   갱신한다. 야간 잡에 아래 한 줄이면 된다.
   ```yaml
   - name: XLSX golden schema sweep (WO-0004B)
     run: npm run qa:ooxml:b
   ```
2. **ZIP64 정책 합의** — B 브라우저 엔진은 ZIP64를 `INVALID_PACKAGE`로 **거부**한다.
   A의 `opc`와 같은 정책인지 확인해 달라(다르면 런타임별 동작 차이가 된다).
3. **서명 파트 픽스처** — `_xmlsignatures/`가 있는 XLSX/PPTX/DOCX 픽스처를 A가 만들면
   B의 보존 계측(비대상 파트 바이트 동일)에 편입하겠다. 현재는 서명 파트가 없어
   `signatureParts` 배지를 검증하지 못했다.
4. **DOCX 지연 로딩** — §4 개선을 A가 하면 B의 성능 표를 다시 재서 Gate G10 증거로 넘기겠다.

### 6.3 G10 Desktop WebView 절차 (B가 실행하지 못한 부분)

1. `npm run build` 번들을 Tauri WebView 페이지에 `<script>`로 주입하고
   `globalThis.parityEngine.runScenario(scenarios, fixtures, 'tauri-webview')` 실행
   (`tests/core/parity/engine-parity.ts`, esbuild 설정은 A `parity-harness.mjs` `build()` 그대로).
2. Node에서 같은 시나리오를 돌려 `compareRunners({node, webview})` — 판정: `exportDigest`·
   `after.revision`·`steps[].valueDigest` 동일.
3. macOS(WebKit)·Windows(WebView2) 각 1회. 결과 JSON을 `docs/engineering-b/wo-0006/`(다음 WO)에 남긴다.
   B가 만든 XLSX 워커는 WebView에서도 같은 번들을 쓰므로 별도 분기가 없다.

## 7. B가 A에 넘기는 확인 결과

- A의 Golden PPTX 16종·DOCX 15종·비정상 9종은 B E2E에서 그대로 열린다(107/107).
- A의 `qa:ooxml`은 Golden 36건이 추가돼도 48 긍정 + 1 부정으로 통과한다.
- A 픽스처 기반 E2E(`workbench-office`, `workbench-b3`)는 B 변경 후에도 전부 통과한다.
