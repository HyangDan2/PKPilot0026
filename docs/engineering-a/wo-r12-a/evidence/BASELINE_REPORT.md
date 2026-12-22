# R1.2 대형 문서 벤치 — 합성 픽스처 · R1.1 기준선 실측 · 30MB XLSX 엔진 병목 조사

- 계약: `/workspace/work/r12/contract-v120-proposal.md` §7 (결정 4), Acting PO FINAL ORDER `#issuecomment-7933052514`
- 작성: Pickle A (R1.2), 2026-12-22
- **예산·합격 기준은 선고정하지 않는다.** 아래는 R1.1(`origin/beta@20a87724c59e85e514498d69ea4757793ae6d818`) 기준선 실측과 R1.2 후보(SHA 미고정, `feat/r12-a-contract-v120`) S1 비교이며, 예산안 승인 요청은 별도다.

## 1. 합성 픽스처 (결정론적, 고정 시드 20261222)

- 생성기: `docs/engineering-a/wo-r12-a/tools/large-fixtures.mjs` (바이너리 미커밋, `--out <dir>`로 생성)
- 템플릿: 저장소 골든 픽스처(`fixtures/pptx/golden/01-minimal.pptx`, `fixtures/docx/base-report.docx`, `fixtures/xlsx/demo-workbook.xlsx`)를 재사용하고 슬라이드/문단/행/미디어만 결정론 생성.
- 등급 목표: S1 10MiB · S2 30MiB · S3 50MiB (±5%). 전 등급 **±0.2% 이내**로 수렴. 실제 수·bytes·sha256·최대 비압축 파트는 `large-fixtures-evidence.json`에 고정.
- 한도 회피: XLSX는 `DEFAULT_XML_RESOURCE_LIMITS.maxElements = 1,000,000`/파트를 넘지 않도록 S2=12시트, S3=20시트로 분산. 모든 최대 파트 < 64MiB(`maxPartBytes`).

| 등급 | 포맷 | bytes | 목표 대비 | sha256(앞12) | 최대 비압축 파트 | 파트 수 |
| --- | --- | ---: | ---: | --- | --- | ---: |
| S1 | pptx | 10,486,725 | +0.01% | `377055649b48` | `ppt/media/image1.png` 417,779 | 220 |
| S1 | docx | 10,486,915 | +0.01% | `568d4561a3f5` | `word/document.xml` 11,005,283 | 26 |
| S1 | xlsx | 10,496,217 | +0.10% | `b02627d4ce84` | `xl/worksheets/sheet2.xml` 12,459,737 | 19 |
| S2 | pptx | 31,460,157 | +0.01% | `3b5e851422af` | `ppt/media/image1.png` 417,654 | 588 |
| S2 | docx | 31,460,745 | +0.01% | `1b9a6dbfd8e2` | `word/document.xml` 33,014,183 | 26 |
| S2 | xlsx | 31,516,903 | +0.19% | `98790ebe8add` | `xl/worksheets/sheet5.xml` 12,479,330 | 27 |
| S3 | pptx | 52,433,538 | +0.01% | `371565359801` | `ppt/media/image1.png` 416,901 | 956 |
| S3 | docx | 52,434,575 | +0.01% | `5f9007eb3072` | `word/document.xml` 55,023,083 | 26 |
| S3 | xlsx | 52,535,166 | +0.20% | `1321f151c685` | `xl/worksheets/sheet3.xml` 12,483,875 | 35 |

## 2. 하네스 (`docs/engineering-a/wo-r12-a/tools/bench-large.mjs`)

- 워크오프 1회: **open → discovery(self 엔진 inspect/render.inspect; R1.1은 신규 함수 미지원이라 기존 inspect로 폴백) → edit 1 op → export → reopen**.
  - edit op: pptx `pptx.shape.setGeometry(slide1, shapeId=2, x+1)` / docx `docx.paragraph.setText(index=1)` / xlsx `xlsx.cell.set(sheet1, A1, string)`.
- 워크오프 1회 예열 + 측정 N회. 각 측정은 **자식 프로세스**에서 실행하고 부모가 `--timeout-ms`로 강제 종료(미완료를 정직하게 `TIMEOUT`으로 기록).
- 지표: ops별 median·p95(nearest-rank, ms), 워크오프 total median·p95, heapUsed delta·RSS·출력 bytes.
- 환경: Node v20.18.1 · Linux x64 · 이 실행 호스트 CPU/RAM은 evidence JSON `environment`에 기록. **Desktop WebView 실기 NOT RUN**(승격 금지), **Chromium 헤드리스는 B 소관**(`qa:perf:b`) 합산 보고.
- R1.1 기준선은 `origin/beta` 워크트리(`/workspace/pk26-r11-base`, 제품 코드 `20a8772`)에서 같은 하네스로 측정.

## 3. R1.1 기준선 실측 (median, ms)

| 등급 | 포맷 | iters | open | discovery | edit | export | reopen | 워크오프 total | heap Δ | RSS | 상태 |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | --- |
| S1 | pptx | 9 | 1082.3 | 342.0 (`slide.inspect`) | 620.7 | 183.5 | 1034.7 | — | 17 MB | 203 MB | RUN |
| S1 | docx | 9 | 1971.3 | 3147.3 (`paragraph.list`) | 6681.4 | 293.4 | 3816.6 | — | 244 MB | 485 MB | RUN |
| S1 | xlsx | 2 | 16723.3 | 146.7 (`sheet.list`) | 10996.1 | 754.3 | 22191.1 | — | 196 MB | 694 MB | RUN |
| S2 | pptx | 1 | 3192.1 | 1058.8 | 1848.3 | 569.8 | 3234.7 | — | 26 MB | 346 MB | RUN |
| S2 | docx | 1 | 2615.1 (실패) | — | — | — | — | — | — | — | **ERROR: UNSAFE_XML 1,843,060 elements > 1,000,000** |
| S2 | xlsx | 1 | — | — | — | — | — | >100,000 | — | — | **TIMEOUT @100s**(12시트 분산 픽스처) |
| S3 | pptx | 1 | 5800.1 | 1989.6 | 3474.8 | 1007.7 | 5728.6 | — | 43 MB | 423 MB | RUN |
| S3 | docx | 0 | — | — | — | — | — | — | — | — | **NOT_RUN** (S2와 같은 한도, 3M+ elements) |
| S3 | xlsx | 0 | — | — | — | — | — | — | — | — | **NOT_RUN** (실측 범위 밖) |

- p95는 대부분 median과 같은 자릿수(±5% 내외). 세부 샘플은 `bench-summary.json`.
- **초기 S2 xlsx(4시트·파트당 XML 요소 1.94M)**는 open 13.6s에서 `UNSAFE_XML … 1,935,837 > 1,000,000`로 거부됐다(`bench-r11-baseline-xlsx-s23-4sheet-unsafe-xml.json`). 12시트로 분산해 재생성한 픽스처가 위 TIMEOUT 실측이다.

## 4. R1.2 후보 S1 비교 (같은 하네스·같은 픽스처)

| 포맷 | open | discovery | edit | export | reopen | 비고 |
| --- | ---: | ---: | ---: | ---: | ---: | --- |
| pptx | 1112.7 (R1.1 1082.3) | **18.3** (`render.inspect`, R1.1 342.0) | 640.4 (620.7) | 191.0 (183.5) | 1062.9 (1034.7) | open/export/reopen +2~3% — 노이즈 범위 |
| docx | 2005.2 (1971.3) | 4111.2 (`render.inspect`, R1.1 3147.3) | **3283.6** (6681.4) | 294.3 (293.4) | 3446.7 (3816.6) | discovery는 신규 render.inspect라 필드가 더 많음. edit·reopen은 `directChildren` O(n²) 스캔 제거로 빨라짐 |
| xlsx | 17560.5 (16723.3) | 197.0 (146.7) | 11746.2 (10996.1) | 775.9 (754.3) | 23680.9 (22191.1) | +5~7% — 동일 코드 경로·분산 변동으로 판단, 후보 고정 시 재측정 필요 |

- S2/S3 후보 재측정은 예산 승인·후보 고정 시점 몫(현재는 R1.1 기준선만 보고).

## 5. 30MB XLSX engines 측 메모리/성능 병목 조사 (판정 3 대응)

S2 xlsx(30MiB·12시트, `share1`…`sheet12`, 각 파트 XML 요소 ~650k) 기준선 실측 분해:

| 단계 | 실측 | 설명 |
| --- | ---: | --- |
| open | **51.8s** (별도 probe; 하네스 54.4s에서 동일 수준) | `OoxmlPackage.open`(unzip + 한도 검사) + `readXlsxSync` 모델 구축 + identity 계산. heap +275MB, RSS 978MB |
| `sheet.list` (mutates:false) | 1.1s | 커널 D-8 경로 — 스냅샷·digest·validate 생략 |
| `cell.set` 1회 (edit) | **32.9~35.3s** | 커널 쓰기 경로: 스냅샷 + digest(before) + run + **전 파트 validate 17.3s** + digest(after) + save/revision |
| `doc.validate()` 단독 | **17.3s** | `OoxmlPackage.validate()`가 전 XML 파트를 `fast-xml-parser`로 재검증 + `scanXmlResources` |
| export | 2.9s | ZIP 재압축(변경 파트 중심) |

**병목 원인(엔진 측)**
1. **쓰기 명령마다 전 패키지 `validate()` 호출** — `D-8`은 `mutates:false`만 생략한다. 30MB xlsx는 시트 XML 12개(압축 해제 ~150MB)를 매 쓰기마다 다시 파싱/검증해 edit 비용의 약 절반(17.3s)을 차지한다. 변경 파트 서브셋 검증 또는 검증 캐시가 필요하다.
2. **전 파트 digest·스냅샷** — `digestParts`가 12시트 바이트(약 150MB)를 매 쓰기 전후로 sha256한다. `changedParts` 판정을 위해 불가피하지만 파트 단위 지연 해시 캐시(변경 파트만 재해시)로 줄일 수 있다.
3. **open 경로의 전 시트 모델 구축·검증** — 30MiB에서 ~52s·RSS ~1GB. `readXlsxSync`가 모든 시트 셀을 JS 모델로 만들며, `OoxmlPackage.open`의 XML 리소스 스캔도 전 파트를 순회한다.
4. **하드 상한: `DEFAULT_XML_RESOURCE_LIMITS.maxElements = 1,000,000`/파트** — 파트당 요소 수가 이를 넘으면(예: 4시트 30MB xlsx 1.94M, 30MB docx 1.84M) `UNSAFE_XML`로 open 자체가 거부된다. `ExecutionLimits`에는 XML 요소 한도 조정 필드가 없다(현재 상수).
5. 이전 B 보고(30MB XLSX Undo/Redo·저장 60~280초 미완료)와 정합: 본 실측에서도 단일 셀 편집+재개방 워크오프가 100s를 넘겨 `TIMEOUT`으로 기록됐다(open 52s + edit 33s + reopen ~52s ≈ 140s 이상).

**개선 후보(제안 — 예산·범위는 PO 승인 후)**: ① 쓰기 경로 변경 파트 한정 validate 또는 파트 digest 재사용, ② `changedParts` 판정을 위한 digest 캐시, ③ open 시 시트 지연 파싱(lazy) 또는 모델 축약, ④ XML 리소스 요소 한도의 `ExecutionLimits` 노출(명시적 조정 옵션) 여부.

## 6. 예산안 승인 요청(초안, 선고정 아님)

- R1.1 기준선 실측을 근거로 S1(10MiB)·S2(30MiB) 항목별 합격 예산과 상대 비퇴화 허용치를 승인해 주시면 R1.2-RC1 후보 고정 시 같은 하네스로 재측정해 delta를 제출하겠습니다.
- S2 docx·S3 docx와 S3 xlsx는 기본 한도(`maxElements`) 또는 100s 워크오프 timeout 때문에 `NOT_RUN`/`TIMEOUT`으로 남겨 두었습니다 — PASS로 승격하지 않습니다.
- Desktop WebView 실기·Chromium 헤드리스 측정은 각각 NOT RUN(승격 금지)/B 소관으로 분리합니다.
