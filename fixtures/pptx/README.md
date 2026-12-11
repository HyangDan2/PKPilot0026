# fixtures/pptx — PPTX 픽스처

**소유: Pickle A (WO-0000A)**

| 파일 | 파트 | 구성 | 쓰는 곳 |
| --- | --- | --- | --- |
| `complex-deck.pptx` | 61 (XML 56 + 바이너리 5) | 슬라이드 5, 텍스트 런 30, 표 5×3(15셀), 차트 1 + 임베디드 워크북, PNG 2 + JPEG 썸네일, 노트 5 + 노트마스터, customXml 3, 테마·마스터·레이아웃 11, printerSettings | 보존 편집 회귀의 기준선 |
| `base-deck.pptx` | 58 | 단순 덱(생성 라이브러리 산출물 계열) | 포맷 판별·단순 열기 |

편집 대상 텍스트는 픽스처에 고정되어 있다:

| 텍스트 | 위치 |
| --- | --- |
| `REPLACE_ME_RUN` | 슬라이드 3, 도형 안 런 1개 |
| `byte-identical unless targeted` | 슬라이드 2, 표 셀 안 런 |
| `Office Standalone` | 슬라이드 1 제목 |
| `Untouched shape with its own style` | 슬라이드 5 캡션 |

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
| 노트 슬라이드 | 5 (파일명 번호 ≠ 슬라이드 번호) |

편집 회귀의 기준은 **"60/61 파트 바이트 동일"**이다. 픽스처를 바꾸면 이 수치와 대상 텍스트를
테스트와 함께 갱신해야 한다.

## 출처와 재현

두 파일 모두 **python-pptx 1.0.2로 작성한 합성 문서**다(생성 라이브러리 산출물은 스키마 결함이 있어
정규화가 필요했다 — `docs/engineering-a/wo-0000/ENGINEERING_REPORT.md` §3.1). 실제 Office 산출물의
다양성(스마트아트·3D·애니메이션 타임라인·OLE)은 아직 없다.

재생성 스크립트는 WO-0000A 선행 PoC 워크스페이스(`scripts/build_pptx_fixture.py`,
`scripts/enrich_fixtures.py`)에 있었고, **이 저장소에는 결정적 TS 생성기로 옮기지 않았다**.
WO-0004A의 골든 픽스처(정상 15종 + 비정상 별도) 작업에서 TS로 재작성한다.

파트 수·관계 수·대상 텍스트는 테스트가 직접 단언하므로, 픽스처를 바꾸면 테스트가 즉시 깨진다
(`packages/pptx/test/preservation.test.ts`).
