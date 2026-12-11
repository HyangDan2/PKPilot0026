# fixtures

리더/라이터가 실제로 읽고 쓰는 바이너리 기준 파일 모음. 각 포맷 디렉터리의 파일은
**생성 스크립트로 재현**되고, 테스트가 이 파일을 직접 읽어 회귀를 잡는다.

| 디렉터리 | 내용 | 생성 |
| --- | --- | --- |
| `xlsx/` | `demo-workbook.xlsx`(ExcelJS 산출물), `demo-workbook.json`(모델 덤프) | `npm run poc:xlsx` |
| `xlsx/` | `browser-workbook.xlsx`(브라우저 엔진 산출물 — 수식·병합·틀 고정·서식), `browser-workbook.json` | `npm run poc:xlsx:browser` |
| `pptx/` | `complex-deck.pptx`(61파트)·`base-deck.pptx`(58파트, axis id 정규화)·`replacement.png` | WO-0000A/0002A(A) — python-pptx 산출물 + 정규화 도구 |
| `docx/` | `complex-report.docx`(23파트)·`base-report.docx`(26파트) | WO-0000A(A) — 선행 PoC의 python-docx 산출물 |
| `pptx/golden/` | 골든 PPTX 16종(최소·표·차트 4종·이미지·노트·도형·유니코드·레이아웃·하이퍼링크·대용량·복합·매크로) | `npm run fixtures:golden` (WO-0004A) |
| `docx/golden/` | 골든 DOCX 15종(스타일·표·이미지·머리글/바닥글·다단·각주·TOC·번호·유니코드·북마크·사용자 스타일·대용량·중첩 표·복합) | `npm run fixtures:golden` (WO-0004A) |
| `corrupt/` | 비정상 문서 9종(잘린 ZIP·콘텐츠 타입 누락·깨진 XML·dangling/중복 관계·ZIP Slip·XXE·ZIP Bomb·암호화 스텁) | `npm run fixtures:golden` (WO-0004A) |

`demo-workbook.xlsx`는 4시트(표지·매출 요약·일정·체크리스트), 수식 15개, 병합 1개,
틀 고정·탭 색을 포함한다. 워크벤치 미리보기는 같은 모델
(`packages/xlsx/src/demo.ts`)을 쓰므로 화면과 파일이 일치한다.

`browser-workbook.xlsx`는 워크벤치의 브라우저 엔진(`packages/xlsx/src/browser`)이 만든 파일로,
E2E가 **열기 → 편집 → 저장 → 재개방** 검증에 쓴다. `demo-workbook.xlsx`는 ExcelJS(독립 구현)가
만든 파일로, 브라우저 리더의 상호운용성 기준값 역할을 한다(두 방향 모두 왕복 차이 0건).

픽스처 4종 모두 Open XML SDK 스키마 검증을 통과한다(WO-0002A A208):
`npx tsx docs/engineering-a/wo-0002/tools/validate-fixtures.ts --edited`.

WO-0004A에서 골든 31종·비정상 9종을 추가했다. 전체 목록과 계측 방법은
`fixtures/GOLDEN_INVENTORY.md`에 있고, 전 픽스처(35종)·편집 산출물(35종)은
`npm run qa:ooxml:a`로 Open XML SDK 전수 검증한다.
