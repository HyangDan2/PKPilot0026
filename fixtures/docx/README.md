# fixtures/docx — DOCX 픽스처

> 스키마 검증: `npx tsx docs/engineering-a/wo-0002/tools/validate-fixtures.ts` → 두 파일 모두 valid (ooxml-validate 0.0.5).
> 그림 교체 테스트는 `fixtures/pptx/replacement.png`(2×2 PNG)를 쓴다.

**소유: Pickle A (WO-0000A)**

| 파일 | 파트 | 구성 | 쓰는 곳 |
| --- | --- | --- | --- |
| `complex-report.docx` | 23 | 문단 11, 표 5×3, 섹션 2, 머리글 3 + 바닥글 1, 이미지 1, 스타일 31(커스텀 `Callout`), 번호매기기, 각주/미주, customXml, 썸네일 | 보존 편집 회귀의 기준선 |
| `base-report.docx` | 26 | 단순 보고서(`docx@9.16.2` 계열 산출물) | 단순 열기·포맷 판별 |

편집 대상 텍스트:

| 텍스트 | 위치 |
| --- | --- |
| `REPLACE_ME_DOCX` | 본문 문단 런 1개 |
| `CELL_TARGET` | 표 0, row 4, col 0 셀 런 |
| `Independent paragraph (must stay byte-identical).` | 본문 다른 문단 |

## 출처

`complex-report.docx`는 python-docx 1.2.0으로 작성한 합성 문서다. `base-report.docx`는 `docx@9.16.2`
계열 산출물이다. 재생성 스크립트는 WO-0000A 선행 PoC 워크스페이스에 있었고, 이 저장소에는
결정적 TS 생성기로 옮기지 않았다(WO-0004A 골든 픽스처 작업에서 재작성).

파트 수·머리글 파트·대상 텍스트는 테스트가 직접 단언한다(`packages/docx/test/preservation.test.ts`).
