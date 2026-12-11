# WO-0004B — Engineering Report

**PKPilot0026 — Office Standalone R1.0** · Pickle B
기준 `origin/beta` **`b7dd229`** → 통합 시점 **`103a2d9`**(WO-0006A, 계약 v1.0.0) · 작업 브랜치 `feat/wo-0004-b` · 작성 2026-12-12
범위: **WO-0004B — Reliability, Fidelity & Performance (B401~B410)**

> 계약(`@pkpilot0026/contracts`)은 WO-0006A에서 **v1.0.0(rc-frozen)**으로 동결됐고, 이 워크오더는
> 계약 표면을 바꾸지 않았다(시그니처·스키마·오류 코드 의미 그대로). A 소유 영역
> (`packages/{contracts,core,opc,pptx,docx}`, `apps/cli`, `adapters/{mcp,node}`)은 **수정하지
> 않았다** — 예외는 A가 B에게 명시 인계한 **G04 결함 1건**(`packages/xlsx/src/session.ts`, B 소유
> 파일)뿐이며 아래 §2.7에 적는다.

---

## 1. 결과 요약

| 항목 | 결과 |
| --- | --- |
| Gate B4 | **PASS** (LibreOffice만 `NOT RUN` — 컨테이너 미설치, §7) |
| 단위 테스트 | **527/527** (47 files) — beta 103a2d9 기준 498 + B 신규 29 |
| E2E | **108/108** — 기존 48 + 신규 60 (`wo-0004b-*` 4개 spec) |
| Open XML SDK | Golden 18종 원본 + 편집 18종 = **36/36 valid** · `qa:ooxml` 48 긍정 + 1 부정 |
| 보존 계측 | 18종 · 파트 **203** · 무편집 바이트 동일 **203/203** · 비대상 변경 **0** · 유실 **0** · 재개방 차이 **0** |
| 성능(브라우저) | 2,000행 XLSX: 워커 열기 **최초 211ms / 재열기 97ms** · 유휴 프레임 최대 공백 **16.7ms**(메인 스레드 경로 100ms) |
| 보안 | 손상·공격 13종 전부 전개 전 거부 · 외부 전송 **0건** |
| G04 (WO-0006A §3.1) | **14/14 PASS** — `changedParts`에 `[Content_Types].xml` 포함, 과다 보고 제거 |
| PR / 머지 | **#31** → `1d2a800`, **#32**(문자 참조 수정) → `469c814` (beta) |
| 배포 | GitHub Pages run `48858116787` success · `https://hyangdan2.github.io/PKPilot0026/` **HTTP 200** · `downloads/pkpilot0026_wo0004b_workbench.png` |
| 회귀 | beta 103a2d9의 기존 단위 498·E2E 48 그대로 통과 |

Gate B4 명령: `npm run typecheck` · `npm test` · `npm run qa:ooxml` · `npm run test:e2e` · `npm run build` — 모두 통과.
WO-0006A 인수 체크: `npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts` → **14/14 PASS**.

---

## 2. 이 워크오더에서 바꾼 것 (요약)

### 2.1 XLSX ZIP/OPC 방어선 (B410)

`packages/xlsx/src/browser/zip.ts`를 다시 썼다. 이전에는 `fflate.unzipSync`에 그대로 넘겼고,
ZIP64·중복 엔트리·경로 탈출·압축 폭탄을 **전개한 뒤에야** 알 수 있었다.

- **전개 전 중앙 디렉터리 검사**: EOCD 스캔 → ZIP64 EOCD locator/extra field/버전 45 이상 →
  `INVALID_PACKAGE`. 중복 이름, 절대경로·`..` 세그먼트 → `INVALID_PACKAGE`.
  엔트리 수(16,384)·엔트리 128MiB·총량 512MiB·압축률 200x(1MiB 초과분) → `LIMIT_EXCEEDED`.
  암호화 ZIP 엔트리(플래그 bit 0) → `UNSUPPORTED_FEATURE`.
- **전개 후 재확인**: 선언 크기 ≠ 실제 전개 크기 → `INVALID_PACKAGE`, 전개 총량 한도 재검사.
- `readZip(bytes, limits)`로 호출자가 한도를 낮출 수 있다(`STRICT_ZIP_LIMITS` 제공, 테스트가 사용).

`packages/xlsx/src/browser/detect.ts`에는 패키지 수준 게이트를 추가했다.

- CFB(OLE) 시그니처(`D0CF11E0…`) → `UNSUPPORTED_FEATURE` (암호화 OOXML은 ZIP이 아니다)
- `EncryptedPackage`/`EncryptionInfo` 파트 → `UNSUPPORTED_FEATURE`
- 모든 `.rels`의 내부 Target 존재 확인 → `DANGLING_RELATIONSHIP`은 `INVALID_PACKAGE`,
  같은 파일 안 중복 `Id` → `INVALID_PACKAGE`
- `.xml`/`.rels`/`.vml`의 `<!DOCTYPE>`/`<!ENTITY>` → `INVALID_PACKAGE`(UNSAFE_XML)
- `assertXlsx(bytes, fileName, { limits, structure })` — 호출자가 이미 통과한 바이트는
  `structure:false`로 재검사를 건너뛸 수 있다(워크벤치가 그렇게 한다).

**오류 코드 정규화**: `WorkbookOpenError.code`는 이제 `INVALID_PACKAGE` ·
`LIMIT_EXCEEDED` · `UNSUPPORTED_FEATURE` · `extension-mismatch`(확장자 불일치) · `empty-file`
중 하나다. 기존 `not-zip`/`not-opc`/`read-failed`는 계약 코드로 매핑했다(테스트 2건 갱신).

### 2.2 XLSX 셀 서식 보존 (B408에서 발견한 결함 수정)

Golden `03-styles`를 계측하면서, **셀 하나를 편집하면 그 시트의 다른 셀 서식이 모델 기준으로
다시 계산되어 테두리 같은 모델 밖 서식이 사라지고 `styles.xml`에 xf가 8개 새로 붙는** 결함을
찾았다(테두리만 있는 셀의 모델 서식은 `undefined`라 `s` 속성이 빠졌다).

수정: 원본 시트 XML에서 셀별 `s="N"`을 보관하고, **열 때의 서식 지문과 현재 모델 서식이 같은
셀**은 계산 대신 원본 `s`를 그대로 다시 쓴다.

- `writer.ts` `PreservedSheetData.cellStyleAttributes`, `cellXml(..., styleOverride)`
- `sheet-patch.ts` `preservedStyleAttributes()` + `patchWorksheetXml(..., { keepOriginalStyle })`
- `package.ts` `baseStyleMap()`/`unchangedStyleCells()` — `baseFingerprints` JSON(행→[값, 결과, 서식, 메모])을
  주소별 서식 JSON 표로 바꿔 비교

결과: 03-styles 편집 후 `styles.xml` 바이트 동일, 추가 xf 0. 서식을 **바꾼** 셀은 기존대로
새 xf를 덧붙인다(모델 밖 테두리는 그 경우에만 사라진다 — 아래 §8 한계).

### 2.3 Web Worker (B405)

- `apps/workbench/src/lib/xlsx-worker.ts` — 워커에서 `openWorkbook` + `openWorkbookPackage`와
  `runCommand('export-xlsx')`를 실행한다. 엔진은 같은 패키지를 그대로 import한다(런타임 fork 없음).
- `xlsx-worker-protocol.ts` — `WorkbookPackage`의 `Map`/`Uint8Array`를 구조화 복제 가능한
  평면 형태로 변환·복원. `Workbook`은 순수 JSON이라 그대로 넘긴다.
- `xlsx-worker-client.ts` — 지연 생성 싱글턴, 60초 타임아웃, 워커 오류 시 **메인 스레드 경로로
  폴백**. `?worker=off` 또는 `localStorage.pk_worker='off'`로 끌 수 있다(비교 측정용).
- 앱 배선(`App.tsx`): XLSX 열기는 **압축 바이트 48KiB 이상**이면 워커, 내보내기는 **400행 초과**
  워크북이면 워커. 작은 파일은 워커 시작 비용이 더 커서 메인 스레드가 빠르다(측정으로 확인).
- 상태 표시에 `워커`/`메인`과 실제 소요(ms)를 표기하고, `window.__pkpilotPerf`에 마지막
  열기/내보내기 기록을 남긴다(성능 증빙·회귀 감시용).

측정(2,000행, 같은 기기·같은 헤드리스 Chromium):

| 경로 | 열기 | Export | 최대 프레임 공백 | 100ms 초과 프레임 |
| --- | ---: | ---: | ---: | ---: |
| 워커 | 210.8ms (재열기 **97.2ms**) | 165.7ms | **16.7ms** | **0** |
| 메인 스레드(`?worker=off`) | 113.4ms | 141.9ms | 100ms | 1 |

→ 최초 1회는 워커 번들 로드로 ~100ms 느리지만, 그 뒤로는 더 빠르고 **입력이 막히지 않는다**.
브라우저 프리뷰 렌더는 여전히 메인 스레드다(가상화로 2,000행에서도 16.7ms 유지).

### 2.4 모바일 레이아웃 (B407에서 발견한 결함 수정)

390×844에서 문서 가로 넘침 **69px**가 있었다. 원인 두 가지:

1. `.app` 그리드의 단일 열이 `auto`라 툴바/상태바의 min-content가 열 폭을 밀어 올렸다 →
   `grid-template-columns: minmax(0, 1fr)` + `.app > * { min-width: 0 }`.
2. 툴바 그룹이 뷰포트보다 넓어도 줄바꿈하지 않았다 → ≤860px에서 `.toolbar__group { flex-wrap: wrap }`.
3. 부수 결함: 명령 패널(`.panel--command`)이 `.panel { display:none }`에 걸려 모바일에서 아예
   보이지 않았다 → ≤860px에서 `display:flex`(하단 서랍).

수정 후 1440×900·390×844 × 라이트/다크 모든 화면에서 넘침 **0px**, 모바일에서
열기→편집→저장→명령 패널 흐름 8/8 통과.

### 2.5 Golden Fixture 18종 + 경계 13종 (B408)

`scripts/build-xlsx-golden-fixtures.py` (openpyxl 3.1.5, Python 3.12):

- **결정적 생성**: `docProps/core.xml` 시각 고정, ZIP 타임스탬프 (2026,1,1), deflate level 6,
  `[Content_Types].xml` 첫 엔트리, **`font` 자식 순서를 CT_Font 스키마 순서로 정규화**
  (openpyxl은 `name→color→sz` 순으로 써서 Open XML SDK가 거부한다). 두 번 실행해 MD5 18/18 일치.
- 정상 18종: 최소·수식·서식·병합·조건부(5규칙+유효성)·표(합계 행)·막대/선/원형 차트·그림 3장·
  메모(vmlDrawing)·정의된 이름/인쇄 영역·틀 고정/숨김 시트·유니코드(RTL·이모지·ZWJ·결합문자)·
  2,000행·복합(표+차트+그림+메모+조건부+병합)·매크로 플래그·OLE 임베디드·외부 링크.
- 경계 13종: 잘린 ZIP·Content_Types 삭제·깨진 XML·dangling rel·중복 rId·ZIP Slip·XXE·
  ZIP64 EOCD locator·중복 엔트리·암호화 스텁(ZIP)·CFB(OLE)·CSV 개명·ZIP 폭탄(8MB, 1,028x).
- 목록·수치는 `fixtures/xlsx/golden/INVENTORY.json`·`INVENTORY.md`.

### 2.7 G04 — XLSX `changedParts` 누락 수정 (WO-0006A §3.1, A 인계)

A가 인계한 결함: sharedStrings가 없던 워크북에 처음 문자열 셀을 쓰면 엔진이
`xl/sharedStrings.xml`을 만들고 `[Content_Types].xml`에 Override를 추가하는데, 성공 응답의
`meta.changedParts`에는 두 파트가 빠져 CC-03(`changedParts` 밖 파트는 입력과 바이트 동일)을
위반했다.

수정(`packages/xlsx/src/session.ts`):

1. `#writeChangedParts()` 시작에서 `buildManifest(this.#pkg.parts)`를 잡고, 쓰기 루프가 끝난 뒤
   `diffManifests(before, after)`의 `added/changed/removed`를 반환한다. 수동 `changed.push`
   목록 대신 **매니페스트 차이를 유일한 원천**으로 삼아 콘텐츠 타입·관계 재작성 같은 부수
   변경이 자동으로 포함된다.
2. 호출부의 `changedPartNames.length > 0 ? ... : #changedPartsSinceOpen()` 폴백을 제거했다.
   빈 배열은 "이 호출이 아무 파트도 바꾸지 않았다"는 정확한 뜻이므로, 열 때부터의 누적 diff로
   대체하면 같은 값을 다시 쓸 때 과다 보고가 된다.

검증: A 도구 `xlsx-contract-report.ts`가 **13/14 → 14/14 PASS**(XC-07 포함). B 회귀 테스트
`packages/xlsx/test/g04-changed-parts.test.ts` 2건 — (a) 첫 문자열 쓰기에서 sharedStrings +
`[Content_Types].xml` 보고 + CC-03, (b) 같은 값 재쓰기는 changedParts `[]`.

### 2.8 보존 계측 하네스 (B408)

`docs/engineering-b/wo-0004/tools/xlsx-preservation.ts` — 18종 각각에 대해

1. 무편집 export가 **모든 파트를 바이트 동일**로 내는지(컨테이너만 재압축),
2. 셀 1개 편집 후 **대상 시트 파트만** 바뀌고 나머지는 바이트 동일인지,
3. 다시 쓴 시트에서 `conditionalFormatting`·`dataValidation`·`extLst`·`drawing`·`oleObjects`·
   `tableParts`·`hyperlinks`·병합·틀고정·autoFilter·definedNames 개수가 줄지 않는지,
4. 매크로·그림·표·차트·customXml·externalLink·vml·theme 파트가 남는지,
5. 재개방 모델이 **재계산된 편집 모델**과 같은지(`diffWorkbooks`, 수식 캐시 포함 비교),

를 계측해 `evidence/xlsx-preservation.json`에 남긴다. 회귀 게이트는
`packages/xlsx/test/b408-preservation.test.ts`가 임계값을 단언한다.

### 2.10 XML 숫자 문자 참조 디코딩 (실기기 확인에서 발견)

배포 후 라이브 화면을 직접 확인하니 `14-large-2000` 헤더가 `&#48264;&#54840;`(번호)로 보였다.
openpyxl은 비ASCII 텍스트를 `&#48264;` 같은 **숫자 문자 참조**로 쓰는데, `fast-xml-parser`를
`htmlEntities:false`로 쓰는 우리 파서가 숫자 참조를 풀지 않았다. 로컬 E2E는 편집한 값과 숫자만
비교해서 이 결함을 놓쳤다.

수정: `browser/xml.ts`에 `decodeXmlCharRefs()`(10진·16진, 범위 밖은 원문 유지)를 두고
`text`·`childText`·`attr` 반환에서 적용한다. 회귀 테스트 `packages/xlsx/test/charref-decoding.test.ts`
3건(디코딩 단위, 골든 한글 헤더, 편집·저장·재개방 이중 인코딩 없음)과 E2E 1건(라이브 표시).

### 2.9 성능 하네스 (B404·B406)

`docs/engineering-b/wo-0004/tools/perf-harness.ts` — Import · Object Discovery · Command ·
Export · Reopen을 워크오프 1 + 5회 측정(중앙값/최소/최대), `process.memoryUsage()` 전후 차이.
XLSX 소형/중형/2,000행/5,000행 합성, PPTX·DOCX 소형/중형/대형.

브라우저 실측은 `tests/e2e/wo-0004b-perf.spec.ts` — 실제 워크벤치에서 업로드→프리뷰 표시
wall time, 앱이 기록한 엔진 소요, `requestAnimationFrame` 간격(최대/95%/100ms 초과 프레임),
CDP `Performance.getMetrics` JSHeapUsedSize 전/후. 결과는 `evidence/perf-browser.json`.

---

## 3. 측정 결과 — Node (엔진, 중앙값 ms)

환경: AMD EPYC 9R14 · 4 vCPU · Linux · Node v24.11.0 · 워크오프 1 + 5회 · GC 미강제.

| 형식 | 픽스처 | 규모 | 바이트 | Import | Discovery | Command | Export | Reopen | heap Δ(import) |
| --- | --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| XLSX | 01-minimal | 소형 | 4,983 | 3.0 | 0.08 | 0.04 | 4.1 | 1.8 | +0.8MB |
| XLSX | 15-mixed-complex | 중형 | 8,934 | 2.2 | 0.19 | 0.02 | 5.4 | 2.2 | −6.5MB |
| XLSX | 14-large-2000 | 대형 | 69,883 | **87.1** | 0.77 | 0.23 | **161.8** | 89.3 | −35.0MB |
| XLSX | synthetic-5000 | 초대형 | 186,209 | **200.7** | 1.33 | 0.41 | **379.6** | 223.2 | +46.0MB |
| PPTX | 01-minimal | 소형 | 28,329 | 11.8 | 14.7 | 2.3 | 1.4 | 11.7 | +9.1MB |
| PPTX | complex-deck | 중형 | 53,860 | 18.1 | 28.5 | 3.3 | 2.3 | 18.0 | +13.6MB |
| PPTX | 14-large-deck | 대형 | 125,884 | 41.6 | 83.5 | 7.3 | 5.3 | 41.3 | +31.8MB |
| DOCX | 01-minimal | 소형 | 36,667 | 91.1 | 74.3 | 100.8 | 11.9 | 92.1 | +11.9MB |
| DOCX | complex-report | 중형 | 20,356 | 7.1 | 9.2 | 8.9 | 0.9 | 7.0 | +4.8MB |
| DOCX | 13-large-doc | 대형 | 37,945 | 90.3 | 91.6 | 103.4 | 11.6 | 90.5 | +14.7MB |

해석:

- XLSX는 행 수에 거의 선형이다(2,000행 import 87ms → 5,000행 201ms). Export는 내부 재개방
  자기검증을 포함한 값이다(161ms/2,000행).
- DOCX는 **문서 크기와 무관하게 문단·런 순회 비용이 크다**(`inspect()`가 전체 런을 만든다).
  01-minimal(1문단)도 91ms — A 소유 엔진 특성이며 B는 측정만 했다. HANDOFF_TO_A §4에 개선
  후보로 넘긴다.
- heap Δ가 음수인 항목은 측정 사이 GC가 돌았다는 뜻이다. **피크가 아니라 전후 차이**이므로
  메모리 상한 근거로 쓰지 않는다(방법 한계 명시).

## 4. 측정 결과 — 브라우저 (실제 워크벤치)

환경: Playwright Chromium headless shell 1259 · 1280×720 · Preview 빌드 · CDP 힙 측정.

| 픽스처 | 경로 | 열기(앱 기록) | 재열기 | Export | 프레임 수 | 최대 공백 | 95% | >100ms |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| 01-minimal (4.9KB) | 메인 | 6.6ms | — | 16.1ms | 7 | 16.7ms | 16.7ms | 0 |
| 15-mixed-complex (8.9KB) | 메인 | 10.7ms | — | 17.5ms | 6 | 16.7ms | 16.7ms | 0 |
| 14-large-2000 (69.9KB) | **워커** | 210.8ms | **97.2ms** | 165.7ms | 23 | **16.7ms** | 16.7ms | **0** |
| 14-large-2000 | 메인 | 113.4ms | — | 141.9ms | 6 | 100ms | 100ms | 1 |

(60fps 기준 프레임 간격은 16.7ms다. 16.7ms = 화면이 한 프레임도 놓치지 않았다는 뜻.)

## 5. 보안 방어 결과 (B410)

| 문서 | 결함 | 결과 코드 | 검출 지점 |
| --- | --- | --- | --- |
| `truncated` | ZIP 후반 절단 | `INVALID_PACKAGE` | EOCD 없음 |
| `missing-content-types` | 필수 파트 삭제 | `INVALID_PACKAGE` | OPC 게이트 |
| `bad-xml` | 닫는 태그 손상 | `INVALID_PACKAGE` | XML 파서 |
| `dangling-relationship` | styles.xml 삭제 | `INVALID_PACKAGE` | 관계 대상 존재 확인 |
| `duplicate-relationship-id` | 같은 rId 재사용 | `INVALID_PACKAGE` | rels 파싱 |
| `path-traversal` | `../evil.xml` | `INVALID_PACKAGE` | 중앙 디렉터리(전개 전) |
| `xxe` | DOCTYPE + 외부 엔티티 | `INVALID_PACKAGE` | XML 안전 스캔 |
| `zip64` | ZIP64 EOCD locator | `INVALID_PACKAGE` | 중앙 디렉터리(전개 전) |
| `duplicate-entry` | 같은 이름 엔트리 2개 | `INVALID_PACKAGE` | 중앙 디렉터리(전개 전) |
| `zip-bomb` | 8MB 0 채움(1,028x) | `LIMIT_EXCEEDED` | 압축률(전개 전) |
| `encrypted-stub` | EncryptedPackage/EncryptionInfo | `UNSUPPORTED_FEATURE` | 패키지 게이트 |
| `cfb-encrypted` | CFB(OLE) 헤더 | `UNSUPPORTED_FEATURE` | 시그니처 |
| `not-a-zip` | CSV를 .xlsx로 | `INVALID_PACKAGE` | ZIP 시그니처 |

- 완화 한도(`maxCompressionRatio: 5000`)에서는 `zip-bomb`이 정상적으로 열린다 — 한도가
  실제로 동작함을 양방향으로 확인(단위 테스트).
- 외부 Relationship(하이퍼링크·externalLink·TargetMode="External")은 열기·미리보기·저장에서
  **자동 접근하지 않는다**. Playwright 라우트로 외부 요청을 전부 abort하며 3형식 E2E에서
  외부 요청 **0건**을 실측했다.
- 열기 실패 후 원본 문서(파일명·셀·객체)가 그대로 남는 것을 13종 × E2E로 확인.

## 6. 변경 파일

| 영역 | 파일 |
| --- | --- |
| XLSX 엔진(B 소유) | `browser/zip.ts`(재작성) `browser/detect.ts` `browser/engine.ts` `browser/reader.ts` `browser/package.ts` `browser/sheet-patch.ts` `browser/writer.ts` `session.ts`(G04) |
| 워크벤치(B 소유) | `App.tsx` `components/Header.tsx` `components/StatusBar.tsx` `styles/app.css` `lib/perf.ts`·`lib/xlsx-worker*.ts`(신규) |
| 테스트 | `packages/xlsx/test/{b408-preservation,b410-security,g04-changed-parts}.test.ts`(신규) `browser-codec.test.ts`·`browser-engine.test.ts`(코드 정규화 반영) `tests/e2e/wo-0004b-{real-files,perf,responsive,security}.spec.ts`(신규) `vitest.config.ts`(타임아웃) |
| 픽스처·도구 | `scripts/build-xlsx-golden-fixtures.py`(신규) `fixtures/xlsx/{golden,corrupt}/`(31파일) `fixtures/xlsx/README.md` `docs/engineering-b/wo-0004/tools/{xlsx-preservation,perf-harness,ooxml-sweep}.ts` |
| 기타 | `scripts/ooxml-oracle.ts`(Golden 36건 추가) `package.json`(스크립트 4개) `README.md`(기준선) `.gitignore`(`tmp/`) |

## 7. LibreOffice — NOT RUN (정직 기록)

컨테이너에 LibreOffice 바이너리가 없다(`which soffice`/`libreoffice` 없음). WO-0004B 지침대로
`NOT RUN`으로 기록하고 다음으로 대체했다.

1. **Open XML SDK 스키마 오라클**: Golden 18 + 편집 18 = **36/36 valid**
   (`qa:ooxml:b`, `evidence/ooxml-validation.json`), `qa:ooxml` 48 긍정 + 1 부정 통제.
2. **재개방 모델 비교**: 18종 재개방 차이 0(`evidence/xlsx-preservation.json`).
3. **브라우저 실제 파일 E2E**: 열기·편집·저장·재개방 29건(`wo-0004b-real-files.spec.ts`).

증빙: `evidence/libreoffice-probe.json`.

## 8. 한계와 남은 위험

1. **LibreOffice 렌더 비교는 없다** — 스키마·재개방·바이트 보존으로 대체했다. 실제 렌더 차이
   (글꼴 대체, 인쇄 레이아웃)는 이 게이트가 잡지 못한다.
2. **서식을 바꾼 셀**은 모델이 표현하는 서식(글꼴·채움·표시형식·정렬)만 새로 쓰므로, 모델 밖
   테두리·보호 서식은 그 셀에서 사라진다(서식을 바꾸지 않은 셀은 원본 `s`를 그대로 쓴다).
   조건부 서식·유효성은 시트 파트에서 보존된다.
3. **메모리 수치는 피크가 아니다** — GC 미강제 환경의 전후 차이다. 5,000행에서 +46MB(RSS
   +0.9MB)는 참고값이며 상한 근거가 아니다.
4. **워커는 XLSX만** — PPTX/DOCX 엔진은 열기 자체가 빠르고(≤42ms), 프리뷰가 메인 스레드이므로
   이번 범위에서 워커로 옮기지 않았다. DOCX 문단 순회(90ms)는 A 엔진 개선 여지로 넘긴다.
5. **ZIP64는 지원하지 않고 거부한다** — 4GiB 이상 ZIP이 필요한 워크북은 열리지 않는다.
   정책상 의도된 거부이며 오류 코드로 구분된다.
6. `qa:ooxml`(A 스크립트)는 CI 워크플로에 아직 없다(워크플로 권한 문제 — A HANDOFF §7과 동일).
   로컬 게이트로 실행했고 증빙을 남겼다.
