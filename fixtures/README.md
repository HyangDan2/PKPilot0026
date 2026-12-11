# fixtures

리더/라이터가 실제로 읽고 쓰는 바이너리 기준 파일 모음. 각 포맷 디렉터리의 파일은
**생성 스크립트로 재현**되고, 테스트가 이 파일을 직접 읽어 회귀를 잡는다.

| 디렉터리 | 내용 | 생성 |
| --- | --- | --- |
| `xlsx/` | `demo-workbook.xlsx`(OPC 컨테이너), `demo-workbook.json`(모델 덤프) | `npm run poc:xlsx` |
| `pptx/` | `complex-deck.pptx`(61파트)·`base-deck.pptx`(58파트) | WO-0000A(A) — 선행 PoC의 python-pptx 산출물 |
| `docx/` | `complex-report.docx`(23파트)·`base-report.docx`(26파트) | WO-0000A(A) — 선행 PoC의 python-docx 산출물 |

`demo-workbook.xlsx`는 4시트(표지·매출 요약·일정·체크리스트), 수식 15개, 병합 1개,
틀 고정·탭 색을 포함한다. 워크벤치 미리보기는 같은 모델
(`packages/xlsx/src/demo.ts`)을 쓰므로 화면과 파일이 일치한다.
