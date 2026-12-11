# fixtures/pptx — PPTX 픽스처

**소유: Pickle A (WO-0000A → WO-0002A)**

| 파일 | 파트 | 구성 | 쓰는 곳 |
| --- | --- | --- | --- |
| `complex-deck.pptx` | 61 (XML 56 + 바이너리 5) | 슬라이드 5, 텍스트 런 30, 표 5×3(15셀), 차트 1 + 임베디드 워크북, PNG 2 + JPEG 썸네일, 노트 2 + 노트마스터, customXml 3, 테마·마스터·레이아웃 11, printerSettings | 보존·구조 편집 회귀의 기준선 |
| `base-deck.pptx` | 58 | 단순 덱(생성 라이브러리 산출물 계열). **차트 axis id 정규화 완료 — 스키마 valid** | 포맷 판별·단순 열기·E2E |
| `replacement.png` | — | 2×2 PNG(77 B) | 그림 바이트 교체 테스트(`pptx.image.replace`·`docx.image.replace`) |

편집 대상 텍스트는 픽스처에 고정되어 있다:

| 텍스트 | 위치 |
| --- | --- |
| `REPLACE_ME_RUN` | 슬라이드 3, 도형 안 런 1개 |
| `byte-identical unless targeted` | 슬라이드 2, 표 셀 안 런 |
| `Office Standalone` | 슬라이드 1 제목 |
| `Untouched shape with its own style` | 슬라이드 5 캡션 |
| `발표자 노트 1: …` | 슬라이드 1 노트(`ppt/notesSlides/notesSlide1.xml`) |

## WO-0001A 인벤토리 기준선 (`complex-deck.pptx`)

테스트가 이 수치를 직접 단언한다(`packages/pptx/test/inventory.test.ts`).

| 항목 | 값 |
| --- | --- |
| 슬라이드 | 5 |
| 도형 | 15 (슬라이드별 4·2·3·2·4) |
| 표 graphicFrame | 1 (5행 × 3열, 15셀) |
| 차트 graphicFrame | 1 (`ppt/charts/chart1.xml` + 임베디드 워크북) |
| 그림 | 2 (`rId` 관계로 미디어 참조) |
| 텍스트 런 | 30 |
| 노트 슬라이드 | 2 (`notesSlide1` ↔ slide1, `notesSlide2` ↔ slide3) |

편집 회귀의 기준은 **"60/61 파트 바이트 동일"**이다. 픽스처를 바꾸면 이 수치와 대상 텍스트를
테스트와 함께 갱신해야 한다.

## WO-0002A 구조 편집 기준선

`packages/pptx/test/{structure,object-control}.test.ts`가 단언하는 값:

| 항목 | 값 |
| --- | --- |
| `p:sldIdLst` id | 256~260 (새 슬라이드는 261부터) |
| 슬라이드 레이아웃 | 전부 `ppt/slideLayouts/slideLayout7.xml` |
| 표 도형 | slide2 `shapeId=3`, 5행×3열 |
| 그림 | slide5 `shapeId=3`(image1) · `shapeId=4`(image2) |
| 노트 없는 슬라이드 | slide2 · slide4 · slide5 |

## 스키마 정규화 — `base-deck.pptx`의 `c:axId`

`base-deck.pptx`는 python-pptx 1.0.2 산출물이고, 차트 `ppt/charts/chart1.xml`에
`c:axId val="-2068027336"` 같은 **음수 axis id**가 6건 있었다. Open XML SDK는 이 속성에
`MaxInclusive 2147483647`을 적용하므로 SDk 검증에서 invalid(6건)였다. axis id는 차트 안에서만
상호 참조되는 식별자라 **부호만 제거한 절대값**으로 바꾸면 `c:axId`/`c:crossAx` 참조 일관성이
유지되고 스키마를 통과한다.

- 정규화 도구: [`tools/normalize-axid.ts`](../../docs/engineering-a/wo-0002/tools/normalize-axid.ts)
- 검증: `npx tsx docs/engineering-a/wo-0002/tools/validate-fixtures.ts [--edited]`
  → 4개 픽스처 + 편집 산출물 모두 **valid** (ooxml-validate 0.0.5)
- 파트 수·텍스트·관계는 그대로다(차트 XML 6개 속성 값만 변경).

## 출처와 재현

`complex-deck.pptx`는 python-pptx 1.0.2로 작성한 합성 문서다(생성 라이브러리 산출물은 스키마 결함이
있어 정규화가 필요했다 — `docs/engineering-a/wo-0000/ENGINEERING_REPORT.md` §3.1).
`base-deck.pptx`는 `pptxgenjs` 계열 산출물에 가까운 단순 덱이며 위 정규화를 거쳤다. 실제 Office
산출물의 다양성(스마트아트·3D·애니메이션 타임라인·OLE)은 아직 없다.

재생성 스크립트는 WO-0000A 선행 PoC 워크스페이스(`scripts/build_pptx_fixture.py`,
`scripts/enrich_fixtures.py`)에 있었고, **이 저장소에는 결정적 TS 생성기로 옮기지 않았다**.
WO-0004A의 골든 픽스처(정상 15종 + 비정상 별도) 작업에서 TS로 재작성한다.

파트 수·관계 수·대상 텍스트는 테스트가 직접 단언하므로, 픽스처를 바꾸면 테스트가 즉시 깨진다
(`packages/pptx/test/preservation.test.ts`).
