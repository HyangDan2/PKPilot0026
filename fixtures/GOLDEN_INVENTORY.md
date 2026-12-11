# Golden Fixture Inventory — WO-0004A

WO-0004A는 **보존 편집 검증에 쓸 수 있는 실제 OOXML 문서**를 31종으로 늘렸다.
기존 문서(선행 워크오더 산출물) 4종과 합쳐 **PPTX 18 / DOCX 17 = 35종**을 계측한다.

- **PPTX 16종** (`fixtures/pptx/golden/`) · **DOCX 15종** (`fixtures/docx/golden/`)
- **비정상 문서 9종** (`fixtures/corrupt/`)
- 생성: `python3 scripts/build-golden-fixtures.py` (python-pptx 1.0.2 / python-docx 1.2.0, Python 3.12)
- 검증: `npx tsx docs/engineering-a/wo-0004/tools/validate-ooxml.ts` — Open XML SDK `ooxml-validate@0.0.5`

생성기는 코어 속성 시각과 ZIP 타임스탬프를 `2026-01-01`로 고정하고, python-pptx가 쓰는
음수 `c:axId`를 절대값으로 보정한다(WO-0002A `normalize-axid`와 같은 규칙). 따라서 같은
환경에서 다시 생성하면 같은 바이트가 나온다.

| 픽스처 | 형식 | 파트 | 바이트 | 객체 | 무엇을 검증하는가 |
| --- | --- | ---: | ---: | ---: | --- |
| `pptx/complex-deck.pptx` | PPTX | 61 | 53,860 | 71 | **기존 문서** — 도형·표·차트+임베디드 워크북·PNG·노트·customXml·마스터/레이아웃/테마 |
| `pptx/base-deck.pptx` | PPTX | 58 | 50,299 | 71 | **기존 문서** — axis id 정규화 기준 덱 |
| `pptx/golden/01-minimal.pptx` | PPTX | 38 | 28,329 | 18 | 최소 덱(1장, 제목 레이아웃) |
| `pptx/golden/02-bullets.pptx` | PPTX | 38 | 28,403 | 22 | 다단 글머리(1~3수준) |
| `pptx/golden/03-table.pptx` | PPTX | 38 | 28,761 | 42 | 6×4 표, 셀 병합(세로·가로), 열 폭 |
| `pptx/golden/04-bar-chart.pptx` | PPTX | 41 | 34,752 | 20 | 묶은 막대 차트 2시리즈 + 임베디드 워크북 |
| `pptx/golden/05-line-chart.pptx` | PPTX | 41 | 34,876 | 20 | 선 차트(마커) + 축 제목 |
| `pptx/golden/06-pie-chart.pptx` | PPTX | 41 | 34,479 | 19 | 원형 차트 + 데이터 레이블(백분율) |
| `pptx/golden/07-scatter-chart.pptx` | PPTX | 41 | 34,796 | 20 | 분산형 차트 2시리즈(XY) |
| `pptx/golden/08-images.pptx` | PPTX | 43 | 37,733 | 25 | PNG·JPEG·투명 PNG, 크롭된 그림 2장 슬라이드 |
| `pptx/golden/09-notes.pptx` | PPTX | 55 | 39,189 | 41 | 슬라이드마다 발표자 노트(별도 파트) |
| `pptx/golden/10-shapes.pptx` | PPTX | 38 | 28,955 | 30 | 자동 도형·회전·그룹 도형·연결선 |
| `pptx/golden/11-unicode.pptx` | PPTX | 38 | 28,761 | 25 | 한국어·漢字·아랍어 RTL·이모지·결합문자·긴 문장 |
| `pptx/golden/12-layouts.pptx` | PPTX | 58 | 37,176 | 74 | 기본 템플릿의 **모든 레이아웃(11종)** 사용 |
| `pptx/golden/13-hyperlinks.pptx` | PPTX | 38 | 28,632 | 21 | 외부 하이퍼링크(https·mailto) — 자동 다운로드 금지 검증 |
| `pptx/golden/14-large-deck.pptx` | PPTX | 231 | 125,884 | 477 | 48장·표·노트 혼합 대용량(파트 231개) |
| `pptx/golden/15-mixed-complex.pptx` | PPTX | 53 | 44,181 | 54 | 표+차트+이미지+노트+그룹+하이퍼링크 복합 |
| `pptx/golden/16-macro-flagged.pptx` | PPTX | 39 | 28,480 | 18 | `vbaProject.bin` 식별·보존(실행 금지) |
| `docx/complex-report.docx` | DOCX | 23 | 20,356 | 55 | **기존 문서** — 표·이미지·머리글/바닥글·섹션 |
| `docx/base-report.docx` | DOCX | 26 | 15,859 | 55 | **기존 문서** — 기준 보고서 |
| `docx/golden/01-minimal.docx` | DOCX | 17 | 36,667 | 3 | 한 문단 |
| `docx/golden/02-headings-styles.docx` | DOCX | 17 | 36,927 | 17 | Heading 1~3·인용·굵게/기울임/밑줄 |
| `docx/golden/03-table.docx` | DOCX | 17 | 37,043 | 24 | 5×4 표, 병합, 음영, 표 스타일 |
| `docx/golden/04-image.docx` | DOCX | 19 | 43,918 | 13 | 인라인 PNG·JPEG 2장 |
| `docx/golden/05-header-footer.docx` | DOCX | 19 | 38,054 | 34 | 첫 페이지 다른 머리글·PAGE/NUMPAGES 필드 |
| `docx/golden/06-multicolumn.docx` | DOCX | 17 | 36,823 | 13 | 2단 → 1단 → 3단 구역 |
| `docx/golden/07-footnotes.docx` | DOCX | 18 | 37,499 | 12 | 각주 파트·각주 참조(편집 시 문단 통째 교체 금지) |
| `docx/golden/08-toc.docx` | DOCX | 17 | 36,897 | 18 | TOC 필드(`w:fldChar`) — 필드 문단 편집 거부 검증 |
| `docx/golden/09-numbering.docx` | DOCX | 17 | 36,788 | 19 | 다단 번호·글머리 목록 |
| `docx/golden/10-unicode.docx` | DOCX | 17 | 37,029 | 13 | 한국어·漢字·RTL·이모지·양쪽 정렬 긴 문장 |
| `docx/golden/11-hyperlinks-bookmarks.docx` | DOCX | 17 | 36,937 | 10 | 외부 하이퍼링크 + 북마크/앵커 |
| `docx/golden/12-styles-theme.docx` | DOCX | 17 | 36,924 | 9 | 사용자 문단·문자 스타일 + 테마 |
| `docx/golden/13-large-doc.docx` | DOCX | 17 | 37,945 | 403 | 150문단 + 표 10개 |
| `docx/golden/14-nested-table.docx` | DOCX | 17 | 37,021 | 17 | 중첩 표 + 가로 방향 구역 |
| `docx/golden/15-mixed-complex.docx` | DOCX | 19 | 39,389 | 28 | 표+이미지+머리글+2단+RTL 복합 |

## 비정상 문서 (`fixtures/corrupt/`)

| 픽스처 | 결함 | 기대 결과 |
| --- | --- | --- |
| `truncated.pptx` | ZIP 후반 40% 절단(중앙 디렉터리 소실) | `INVALID_PACKAGE` |
| `missing-content-types.docx` | `[Content_Types].xml` 삭제 | `INVALID_PACKAGE` |
| `bad-xml.pptx` | 슬라이드 XML 닫는 태그 손상 | `INVALID_PACKAGE` (`MALFORMED_XML`) |
| `dangling-relationship.docx` | 관계가 가리키는 `styles.xml` 삭제 | `INVALID_PACKAGE` (`DANGLING_RELATIONSHIP`) |
| `duplicate-relationship-id.docx` | 같은 `rId` 재사용 | `INVALID_PACKAGE` (`DUPLICATE_RELATIONSHIP_ID`) |
| `path-traversal.pptx` | `../evil.xml` 엔트리(ZIP Slip) | `INVALID_PACKAGE` |
| `xxe.docx` | `<!DOCTYPE>` + 외부 엔티티 참조 | `INVALID_PACKAGE` (`UNSAFE_XML doctype`) |
| `zip-bomb.pptx` | 8MB 0으로 채운 파트(압축 36KB) | 한도 이내면 열림, 낮춘 한도에서 `LIMIT_EXCEEDED`(전개 전) |
| `encrypted-stub.docx` | `EncryptedPackage`/`EncryptionInfo` | `UNSUPPORTED_FEATURE`(열기 거부) |

## 계측 방법

`tests/support/preservation.ts`가 각 픽스처를 열어

1. 무편집 export가 원본과 바이트 동일한지(No-op 100%),
2. 텍스트 하나를 편집해 **원본·산출물 파트 해시**를 비교(비대상 파트 변경 0),
3. 재열기 후 구조 검증(관계·콘텐츠 타입·중복 Id)과 객체 수,
4. 이미지·차트·임베디드·테마·스타일·폰트 파트 바이트 동일,

을 계산한다. 결과는 `docs/engineering-a/wo-0004/evidence/preservation-metrics.json`에
남고 `tests/core/gate-a4.test.ts`가 임계값을 단언한다.
