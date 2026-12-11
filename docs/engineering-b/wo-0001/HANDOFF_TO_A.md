# HANDOFF TO PICKLE A — WO-0001B 기준선 인수인계

| 항목 | 값 |
| --- | --- |
| 작성 | Pickle B → Pickle A |
| 기준 커밋 | `beta` (`2bd5d91`, WO-0000A A0 + WO-0001A A1 머지 후) |
| 범위 | B가 확정한 XLSX 계약 세션, A 계약·OPC와의 접점, PPTX/DOCX 배선 결과, 오라클 연동, 남은 요청 |
| 수정 금지 영역 | `packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/mcp` — B는 한 줄도 수정하지 않았다 |

---

## 1. 요청 6건 처리 결과

| # | A의 요청 | B의 처리 |
| --- | --- | --- |
| 1 | `feat/wo-0000-a` → `beta` 병합 후 SHA 통지 | `beta` = **`2bd5d91`** (A0 `950abd6` + A1 `7941131` + 최종 SHA #7 위로 동기화) |
| 2 | 워크벤치 `@pkpilot0026/{pptx,docx}`(+`/create`) alias·지연 로딩 | 완료 — `vite.config.ts`·`tsconfig.json` alias, `import()` 지연(create 청크 216/369 kB 분리), PPTX/DOCX 화면·편집·저장 E2E 6건 |
| 3 | CI 야간 잡(Node 24) `ooxml-validate` + 음성 통제 | 완료 — `npm run qa:ooxml`(긍정 3·부정 1), `ci.yml` `ooxml` 잡 + `ooxml-nightly.yml`(KST 03:10) |
| 4 | XLSX를 `PartStore`/`ExecutionResult`로 이행, `PackagePartStore` 재사용 | 완료 — `XlsxDocument`가 A의 `PackagePartStore`·`identityFor`·`revisionOf`·`metaFor`·`validateSchema`를 그대로 사용 |
| 5 | `package-lock.json` 변경 검토 | 완료 — A OSS 4종 추가 후 `npm install` → `npm ci` 클린 설치 확인. B는 새 OSS 없음(fflate·fast-xml-parser는 A와 같은 버전 재사용) |
| 6 | `docs/release/` OSS 라이선스 표 | B 범위에서 정리(ENGINEERING_REPORT 7절). `docs/release/`는 A/PO 소유라 손대지 않았다 — 7절 표를 그대로 옮겨 쓰면 된다 |

## 2. B가 확정한 XLSX 표면 (A가 위에 얹을 것)

### 2.1 계약 세션 — `@pkpilot0026/xlsx/session`

```ts
import { XlsxDocument, xlsxEngine, XLSX_CAPABILITY } from '@pkpilot0026/xlsx/session';

const doc = XlsxDocument.open(bytes, { documentId: 'doc:caller-issued' });
doc.inspect();                                        // DocumentInventory
const r1 = await doc.readUsedRange(doc.context(), '매출 요약');   // ExecutionResult<RangeView>
const r2 = await doc.setCellValue(doc.context(),       // ExecutionResult<CellRef>
  { sheet: '매출 요약', address: 'B2' }, { kind: 'number', value: 123 });
await doc.export();                                    // 변경 없으면 입력 바이트 그대로
```

- `DocumentSession` + `XlsxEngineSurface` 구현. `xlsxEngine`은 `OfficeEngine` 바인딩(`format: 'xlsx'`).
- 함수 id: `xlsx.sheet.list` · `xlsx.sheet.read` · `xlsx.cell.set` (입력 스키마: `packages/xlsx/src/schemas.ts`).
- 지원: `readUsedRange` · `setCellValue` · `preservedParts` · `execute` · `inspect` · `export`.
- `meta.changedParts`는 **파트 매니페스트 diff**에서만 나온다. `revisionAfter` === `sha256(export bytes)`
  (CC-05 테스트 있음). 실패 시 문서 바이트를 싣지 않고, `export()`는 입력 바이트를 유지한다(CC-06).
- `CancellationSignal`은 협조적: `ctx.signal.aborted`면 쓰기 전에 `recoverable: true` 실패.

### 2.2 `PartStore` 사용 방식

- 열기: `OoxmlPackage.open()` → `PackagePartStore` (A 구현 그대로).
- 쓰기: **바뀐 시트 파트 + 필요 시 styles/sharedStrings/workbook만** `writePart`.
  테마·차트·이미지·customXml·docProps는 건드리지 않는다(단위 테스트로 테마 파트 바이트 동일 확인).
- `preservedParts()` = 열 때 매니페스트 대비 unchanged 목록.
- 시트 파트는 모델 수준 재작성이므로 그 안의 조건부 서식·데이터 유효성은 보존되지 않는다 →
  `meta.unsupported`에 `conditionalFormatting`/`dataValidation` (action `ignored`).

### 2.3 표기·정체성

- `partName` 표기 통일 반영: `writeXlsxParts().partNames`, 명령 결과 `partNames`, 감사 `partName`.
- `documentId`는 호출자 발급·영속. 워크벤치는 `파일명+contentHash → id`를 localStorage에 남겨
  재개방에서도 같은 id를 쓴다(엔진은 `contentHash` 검증만).

## 3. PPTX/DOCX 배선 결과 (B108 = PASS, 계약 0.2.1 기준)

A1이 올린 `PptxShapeView` 인벤토리를 **탐색기 하위 트리로 노출**했다(선택 슬라이드의 도형·표 + 텍스트 요약,
최대 40개). `pptx.text.find/replace`·표/노트 생성 UI는 WO-0002 통합에서 확장한다(엔진 표면은 이미 준비됨).

- 열기: `PptxDocument.open`/`DocxDocument.open` (엔진은 **지연 로딩**).
- 화면: 슬라이드/구역 목록 · 런 표(텍스트 편집, Enter 적용) · 정체성(documentId·리비전) ·
  패키지 검증 · 미지원 기능 카드.
- 저장: `session.export()` 그대로. 변경이 없으면 **입력 바이트 동일**(E2E가 SHA-256 비교).
- 생성: `@pkpilot0026/pptx/create`·`docx/create` 지연 로드 후 즉시 같은 세션으로 열어 편집.
- 하지 않은 것: `pptx-preview`/`docx-preview` 렌더, 슬라이드 삭제/이동(엔진 미지원), 차트/이미지 편집.

## 4. 오라클 연동 (요청 3)

`scripts/ooxml-oracle.ts` → `npm run qa:ooxml`.

- 긍정: `fixtures/xlsx/browser-workbook.xlsx`, 브라우저 엔진 생성 데모, 세션 편집 후 내보내기 → **valid**
- 부정: `[Content_Types].xml` 제거본 → **invalid**(필수 파트 누락)
- 환경: `OOXML_VALIDATE_SKIP_ATTESTATION=1`(CI에서 gh 인증 없음), libicu 없는 환경은
  `DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1`(스크립트 기본값).
- CI: `ci.yml` `ooxml` 잡(Node 24, `quality` 이후) + `ooxml-nightly.yml`(schedule `10 18 * * *`).
  워크플로 파일은 GitHub App에 `workflows` 권한이 없어 **웹 세션 커밋**으로 올렸다.

### 4.1 오라클이 찾은 기준 픽스처 결함 (A 확인 요청)

| 파일 | 결과 | 내용 |
| --- | --- | --- |
| `fixtures/pptx/base-deck.pptx` | **invalid (6)** | python-pptx가 만든 차트 `c:axId val="-2068027336"` — `UInt32` 위반. 실제 PowerPoint도 복구 대상으로 볼 수 있다 |
| `fixtures/xlsx/demo-workbook.xlsx` | **invalid (1)** | ExcelJS의 `CT_Font` 자식 순서(`color → family → scheme → sz → name`) |
| B 산출물 3종 | **valid** | 위 폰트 순서를 `b·i·u → sz → color → name → family`로 고정 |

B108 QA에서 A 엔진의 왕복은 "변경 파트만"이라 이 결함을 **보존**한다(즉, 원본이 invalid면 결과도 invalid).
A 쪽에서 (a) 픽스처를 SDK valid로 재생성하거나 (b) 알려진 기준선 결함으로 문서화하는 것을 권한다.

## 5. 남은 접점·요청

1. **`docs/release/` OSS 표**: ENGINEERING_REPORT 7절 표(fflate·fast-xml-parser·pptxgenjs·docx, 모두 MIT)를
   A605 산출물에 반영.
2. **`CommandResult` 계약화**: 워크벤치 명령 패널은 `packages/xlsx/src/browser/command.ts`의
   `CommandResult`(id·status·duration·summary·data·warnings·error)를 쓴다. 계약에 올리면 import만 바꾼다.
3. **A1 표면 노출**: `pptx.slide.inspect`(도형 좌표·표)와 `pptx.text.find/replace`를 워크벤치 탐색기/인스펙터에 연결.
4. **렌더 프리뷰**: Gate B2에서 `pptx-preview`/`docx-preview` 채택 시 "엔진 왕복 결과 vs 프리뷰 렌더" 대조 QA 필요.
5. **미지원 기능 보존**: 차트·이미지 편집이 필요해지면 XLSX도 `PartStore` 위 파트 단위 편집으로 확장한다
   (현재는 시트 파트 재작성).

## 6. 테스트·경계 (A도 같은 규칙)

1. `packages/*/src`는 DOM·Node API 비의존(`tests/core/purity.test.ts`).
2. 입출력은 `Uint8Array`만.
3. 네트워크 호출 금지(`tests/core/offline.test.ts`) — E2E도 같은 오리진 GET만 허용.
4. CI는 Node 20·24 매트릭스 + ooxml 잡(Node 24).
5. B는 A 소유 파일을 수정하지 않았다 — `git diff --stat origin/beta -- packages/contracts packages/core packages/opc packages/pptx packages/docx apps/cli adapters/mcp` 결과 비어 있음.

## 7. 인수 체크리스트

- [ ] `npm ci && npm run typecheck && npm test && npm run build` (Node 20/24)
- [ ] `npm run qa:ooxml` 통과(바이너리 최초 1회 다운로드 ~40 MB)
- [ ] `fixtures/pptx/base-deck.pptx` 스키마 결함(차트 axId) 처리 방침 결정
- [ ] `docs/release/` OSS 표 반영
- [ ] `main` 병합은 PO 승인 후에만
