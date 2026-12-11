# XLSX Golden Fixtures — WO-0004B (B408)

`fixtures/xlsx/golden/`의 18종은 **실제 Excel 파일**이다(openpyxl 3.1.5 생성, 고정 타임스탬프).
`fixtures/xlsx/corrupt/`의 13종은 손상·경계·공격 문서로, 엔진이 전개 전에 거부해야 한다.

- 생성: `npm run fixtures:xlsx` (= `python3 scripts/build-xlsx-golden-fixtures.py`)
  - 같은 환경에서 다시 실행하면 **같은 바이트**(MD5 18/18 일치)가 나온다.
  - 스타일 `font` 자식 순서를 스키마(CT_Font) 순서로 정규화하고, `docProps/core.xml` 시각을
    `2026-01-01T00:00:00Z`로 고정한다.
- 목록·파트 수: `INVENTORY.md` · `INVENTORY.json`
- 스키마 검증: `npm run qa:ooxml:b` — 원본 18 + 편집 산출물 18 = **36/36 valid**
- 보존 계측: `npm run qa:preservation:b` — 비대상 파트 변경 0 · 유실 0 · 재개방 차이 0

| 묶음 | 픽스처 |
| --- | --- |
| 정상·수식·서식 | `01-minimal` `02-formulas` `03-styles` `13-unicode` |
| 병합·조건부·표 | `04-merges` `05-conditional` `06-table` |
| 차트·그림·메모 | `07-chart-bar` `08-chart-multi` `09-images` `10-comments` |
| 구조·이름·패널 | `11-defined-names` `12-panes-hidden` |
| 대용량 | `14-large-2000` (2,000행 × 6열, 수식 2,000개) |
| 복합·특수 파트 | `15-mixed-complex` `16-macro-flagged` `17-embedded-ole` `18-external-links` |

`16-macro-flagged`의 `vbaProject.bin`, `17-embedded-ole`의 OLE·그림, `18-external-links`의
외부 하이퍼링크/externalLink 관계는 **실행·접근하지 않고 식별·보존**만 한다(B410).
