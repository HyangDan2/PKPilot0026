# R1.2 B-4 — 실제 Office 상호운용성 체크리스트 및 증빙 구조

- 작성: 2026-12-22, Pickle B
- 기준선: `beta@20a87724c59e85e514498d69ea4757793ae6d818`, Contract v1.1.0 `rc-frozen` 103함수
- 원칙: 구조 계층(Open XML SDK 오라클·OPC 불변식·재개방 자기검증·체크리스트)으로 R1.2를 진행하고, **실제 Microsoft Office·LibreOffice 실기 항목은 모두 `NOT RUN`으로 분리 유지**한다. 실기 증거 없는 PASS 승격 금지 — `releaseReady: false`, `B4` 미승격, OS 한글 IME `NOT RUN`, Desktop `G10` `NOT RUN`, `m-6` R2.0 전 이월.
- 상태 값: `NOT RUN` · `PASS` · `FAIL` · `BLOCKED` (증빙 없이 `PASS` 금지). 실기 증빙이 생기면 담당·환경·증빙 경로를 채우고 상태를 바꾼다.

## 1. 입력 기준선(현재 저장소 픽스처 SHA-256)

아래 파일을 실제 Office에서 열어 결과를 비교한다. 내보낸 파일(Workbench 저장본)의 SHA-256은 증빙 `result.json`에 별도 기록한다.

| 형식 | 파일 | SHA-256 |
| --- | --- | --- |
| PPTX | `fixtures/pptx/complex-deck.pptx` | `fadf6cc411ea38000c886da01e2c6b46fde86d162327024d3043caab35af6345` |
| PPTX | `fixtures/pptx/base-deck.pptx` | `84dfcad80b61f5adf8acb5b7e14a70097f9bc9e246eeeb5e3dfb32f72bddf7d6` |
| DOCX | `fixtures/docx/complex-report.docx` | `9b68a49caf8633e437d96ad2fbb406547ab79a674306839a7abb518b35d210d0` |
| DOCX | `fixtures/docx/base-report.docx` | `a3c0c6a4754737e55f7f5c3c2ea452229cc4e12cef0177b698d5e5b5b52d8969` |
| XLSX | `fixtures/xlsx/browser-workbook.xlsx` | `4f86af1624e2825967a54d14ec4e42bfb9d2d3d0302096b47b920843e652e28a` |
| XLSX | `fixtures/xlsx/golden/03-styles.xlsx` | `af6c561abd1842d2401fe31bf26e3ca1e732b9d32f2670a6bcf4cfcd7c5bce54` |
| XLSX | `fixtures/xlsx/golden/04-merges.xlsx` | `b98468388008998dfe0c4c2da563ade5186c878cc59753f5475a7eacfbcfb742` |
| XLSX | `fixtures/xlsx/golden/11-defined-names.xlsx` | `66ceb58b19c676c90ce77d8e79fc98ea0203dff18e04e30a3af21378eee9dc63` |
| XLSX | `fixtures/xlsx/golden/15-mixed-complex.xlsx` | `01347c36397381aef90721183064ef7116357ef3955a385a58c8e3c61e00162f` |

## 2. 환경 기록란(실기 시 채움 — 현재 비어 있음 = NOT RUN)

| 환경 ID | 앱 | OS/디바이스 | 빌드/버전 | 담당 | 기록일 | 비고 |
| --- | --- | --- | --- | --- | --- | --- |
| E-PPT-WIN | Microsoft PowerPoint | Windows 11 x64 (실기 PC) | — (미기록) | PO/B 실기 담당 | — | Desktop G10과 별도 |
| E-PPT-MAC | Microsoft PowerPoint | macOS arm64 | — (미기록) | PO/B 실기 담당 | — | — |
| E-PPT-LO | LibreOffice Impress | Linux/Windows/macOS 중 실기 | — (미기록) | PO/B 실기 담당 | — | 버전 명시 |
| E-WORD-WIN | Microsoft Word | Windows 11 x64 | — (미기록) | PO/B 실기 담당 | — | — |
| E-WORD-MAC | Microsoft Word | macOS arm64 | — (미기록) | PO/B 실기 담당 | — | — |
| E-WORD-LO | LibreOffice Writer | 실기 | — (미기록) | PO/B 실기 담당 | — | — |
| E-EXCEL-WIN | Microsoft Excel | Windows 11 x64 | — (미기록) | PO/B 실기 담당 | — | — |
| E-EXCEL-MAC | Microsoft Excel | macOS arm64 | — (미기록) | PO/B 실기 담당 | — | — |
| E-EXCEL-LO | LibreOffice Calc | 실기 | — (미기록) | PO/B 실기 담당 | — | — |

## 3. 공통 증빙 형식

각 항목은 `docs/engineering-b/r12-interop/evidence/<CHECKLIST_ID>/` 폴더에 아래를 남긴다(바이너리 대용량 파일은 Git에 커밋하지 않고, **파일명·SHA-256·관찰 내용을 `result.json`에 기록**한다. 증빙 원본은 지정 저장소·드라이브에 보관).

1. **열기 화면 스크린샷(PNG)** 또는 **내보낸 PDF** — 앱 제목/버전과 열린 결과가 보이도록 캡처. 수정 경고·복구 대화상자가 없음을 증명.
2. **내보낸/재저장 파일**과 SHA-256 — Workbench 원본 내보내기 파일, 실제 Office에서 열어 저장한 파일(가능한 경우).
3. **PDF 내보내기(앱의 PDF 내보내기 기능)** — 렌더링 비교용(페이지·슬라이드·시트 수와 텍스트·표·병합셀·다중 런 확인).
4. **`result.json`** — 아래 템플릿(상태·환경·관찰·증빙 목록). 실기 증거 없으면 `status: "NOT RUN"` 유지.
5. 실패 시 **오류 대화상자/복구 로그 스크린샷**과 재현 순서·기대/실제를 함께 남긴다.

`result.json` 템플릿:

```json
{
  "checklistId": "IOP-PPT-01",
  "status": "NOT RUN",
  "app": "Microsoft PowerPoint",
  "appVersion": "",
  "os": "",
  "device": "",
  "owner": "",
  "testedAt": "",
  "inputFixture": "fixtures/pptx/complex-deck.pptx",
  "inputSha256": "fadf6cc411ea38000c886da01e2c6b46fde86d162327024d3043caab35af6345",
  "exportedFile": "",
  "exportedSha256": "",
  "observations": "",
  "expectedVsActual": "",
  "evidenceFiles": [],
  "blocking": ""
}
```

## 4. PowerPoint (MS PowerPoint · LibreOffice Impress) 체크리스트

| ID | 환경 | 입력/시나리오 | 기대 결과 | 증빙 | 담당 | 상태 |
| --- | --- | --- | --- | --- | --- | --- |
| IOP-PPT-01 | E-PPT-WIN | Workbench에서 `complex-deck.pptx`를 열어 **무편집 내보내기** → MS PowerPoint로 열기 | 복구·수정 경고 없음. 슬라이드 5장·제목·표·차트·그림·그룹 도형이 원본과 동일하게 보임 | 열기 스크린샷, PDF, exported SHA-256 | PO/B 실기 담당 | NOT RUN |
| IOP-PPT-02 | E-PPT-MAC | IOP-PPT-01 동일 파일을 macOS PowerPoint로 열기 | 동일(폰트 대체만 허용, 텍스트·개체 손실 없음) | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-PPT-03 | E-PPT-LO | IOP-PPT-01 파일을 LibreOffice Impress로 열기 | 복구 경고 없음. 슬라이드·표·차트 프레임·이미지·그룹 배치 유지 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-PPT-04 | E-PPT-WIN | 슬라이드 3 도형 3의 다중 런 문단을 Workbench에서 편집·저장 → PowerPoint로 열기 | 편집한 텍스트만 바뀌고 같은 문단의 다른 런 서식·문단 수·다른 슬라이드는 유지 | 전후 스크린샷, roundtrip 파일 SHA-256 | PO/B 실기 담당 | NOT RUN |
| IOP-PPT-05 | E-PPT-WIN | Workbench에서 슬라이드 추가·삭제·복제 후 내보내기 → PowerPoint로 열기 | 슬라이드 순서·수·마스터/레이아웃 관계 정상, 복구 경고 없음 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-PPT-06 | E-PPT-WIN | 표가 있는 슬라이드(슬라이드 2)에서 셀 텍스트 편집 후 저장 → PowerPoint로 열기 | 표 5×3 구조·셀 텍스트·테두리 유지, 편집 셀만 변경 | 스크린샷, PDF, roundtrip SHA-256 | PO/B 실기 담당 | NOT RUN |
| IOP-PPT-07 | E-PPT-LO | IOP-PPT-04 편집본을 Impress로 열고 다시 저장 | 경고 없이 열리고 저장 후에도 슬라이드 수·텍스트·표 유지 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-PPT-08 | E-PPT-WIN | 자동 저장/복구 유발 없이 열기 후 앱 종료 → 재실행 | PowerPoint 복구 창이 뜨지 않음(패키지 구조 정상) | 스크린샷(또는 부재 기록) | PO/B 실기 담당 | NOT RUN |

## 5. Word (MS Word · LibreOffice Writer) 체크리스트

| ID | 환경 | 입력/시나리오 | 기대 결과 | 증빙 | 담당 | 상태 |
| --- | --- | --- | --- | --- | --- | --- |
| IOP-WORD-01 | E-WORD-WIN | Workbench에서 `complex-report.docx` 무편집 내보내기 → MS Word로 열기 | 복구·수정 경고 없음. Heading1·Callout·ListParagraph 문단 모양, 다중 런 강조, 표 5×3, 섹션 나눔 유지 | 열기 스크린샷, PDF, exported SHA-256 | PO/B 실기 담당 | NOT RUN |
| IOP-WORD-02 | E-WORD-MAC | IOP-WORD-01 동일 파일을 macOS Word로 열기 | 동일(폰트 대체만 허용) | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-WORD-03 | E-WORD-LO | IOP-WORD-01 파일을 LibreOffice Writer로 열기 | 경고 없음. 문단 스타일·표·번호 목록·헤더/푸터·이미지 자리 유지 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-WORD-04 | E-WORD-WIN | 문단 2(독립 문단) 편집 후 저장 → Word로 열기 | 편집 문단만 변경, 다른 문단·스타일·표·섹션 속성 바이트 수준 보존 | 전후 스크린샷, roundtrip SHA-256 | PO/B 실기 담당 | NOT RUN |
| IOP-WORD-05 | E-WORD-WIN | 다중 런 문단 1 끝에 텍스트 추가 후 저장 → Word로 열기 | 기존 굵게·기울임·색·하이퍼링크 런 서식이 그대로이고 추가 텍스트만 표시 | 스크린샷, roundtrip SHA-256 | PO/B 실기 담당 | NOT RUN |
| IOP-WORD-06 | E-WORD-WIN | 문단 분할(Enter)·병합(Backspace) 후 저장 → Word로 열기 | 문단 수·순서·표 위치 정상, 스타일 상속 예상대로(본문 직계만) | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-WORD-07 | E-WORD-WIN | 표 셀 텍스트 편집 후 저장 → Word로 열기 | 표 5×3 구조와 다른 셀 내용 유지 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-WORD-08 | E-WORD-LO | IOP-WORD-04 편집본을 Writer로 열고 다시 저장 | 경고 없이 열림, 문단 수·스타일·표 유지 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |

## 6. Excel (MS Excel · LibreOffice Calc) 체크리스트

| ID | 환경 | 입력/시나리오 | 기대 결과 | 증빙 | 담당 | 상태 |
| --- | --- | --- | --- | --- | --- | --- |
| IOP-XLSX-01 | E-EXCEL-WIN | Workbench에서 `browser-workbook.xlsx` 무편집 내보내기 → MS Excel로 열기 | 복구 경고 없음. `A1:D1` 병합, 시트 2개, 굵게·채움·글자색·표시 형식·틀 고정·수식 결과 유지 | 열기 스크린샷, PDF, exported SHA-256 | PO/B 실기 담당 | NOT RUN |
| IOP-XLSX-02 | E-EXCEL-MAC | IOP-XLSX-01 동일 파일을 macOS Excel로 열기 | 동일(폰트 대체만 허용) | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-XLSX-03 | E-EXCEL-LO | IOP-XLSX-01 파일을 LibreOffice Calc로 열기 | 경고 없음. 병합·서식·수식·시트 순서 유지 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-XLSX-04 | E-EXCEL-WIN | B3 값 편집 후 저장 → Excel로 열기 → **데이터 → 모두 다시 계산** | D3·D6 의존 수식이 새 값으로 재계산되고 `fullCalcOnLoad` 동작, `#REF!` 없음 | 스크린샷, roundtrip SHA-256 | PO/B 실기 담당 | NOT RUN |
| IOP-XLSX-05 | E-EXCEL-WIN | `03-styles.xlsx`의 서식 셀(A1·A2·B1·C1·B3 등) 열기 | 굵게·기울임·밑줄·글자색·채움·숫자/백분율/날짜/통화 표시 형식이 Excel에서 동일 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-XLSX-06 | E-EXCEL-WIN | `04-merges.xlsx` 열기 | 병합 `A1:D1`, `A2:A4`, `B5:D6` 유지, 병합 슬레이브 값 없음 | 스크린샷 | PO/B 실기 담당 | NOT RUN |
| IOP-XLSX-07 | E-EXCEL-WIN | `11-defined-names.xlsx` 열기 → 이름 관리자 확인 | definedNames(전역·시트 범위 `localSheetId`)와 수식 참조가 유효 | 스크린샷 | PO/B 실기 담당 | NOT RUN |
| IOP-XLSX-08 | E-EXCEL-WIN | `15-mixed-complex.xlsx`에서 셀 편집·저장 → Excel로 열기 | 조건부 서식·데이터 유효성·표·차트·이미지·OLE 등 보존 기능이 유지되고 복구 경고 없음 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-XLSX-09 | E-EXCEL-LO | IOP-XLSX-04 편집본을 Calc로 열고 다시 저장 | 경고 없이 열리고 병합·서식·수식 유지 | 스크린샷, PDF | PO/B 실기 담당 | NOT RUN |
| IOP-XLSX-10 | E-EXCEL-WIN | Workbench에서 시트 이름 변경(특수문자·공백 포함, 예: `2026 매출-요약`) 후 저장 → Excel로 열기 | 시트명이 그대로 보이고, 현재 103함수 범위 밖 참조(다른 시트 수식·definedNames·차트)가 있으면 `meta.unsupported` 보고와 실제 Excel 동작 차이를 기록한다. **Contract v1.2.0 승인 전 재작성 구현은 보류** | 스크린샷, unsupported 보고 캡처, roundtrip SHA-256 | PO/B 실기 담당 | NOT RUN |

## 7. Desktop 앱(별도 게이트 — 본 체크리스트와 분리)

| ID | 환경 | 시나리오 | 기대 결과 | 증빙 | 담당 | 상태 |
| --- | --- | --- | --- | --- | --- | --- |
| IOP-DESK-01 | Windows 11 x64 + WebView2 | 설치본 실행·파일 열기·저장 | G10 실기 게이트에서 별도 판정 | G10 증빙 | PO/B 실기 담당 | NOT RUN |
| IOP-DESK-02 | macOS 12+ arm64 | 설치본 실행·파일 열기·저장 | G10 실기 게이트에서 별도 판정 | G10 증빙 | PO/B 실기 담당 | NOT RUN |

## 8. 현재 결과 요약

| 구분 | 총 항목 | PASS | FAIL | BLOCKED | NOT RUN |
| --- | ---: | ---: | ---: | ---: | ---: |
| PowerPoint · LibreOffice Impress | 8 | 0 | 0 | 0 | 8 |
| Word · LibreOffice Writer | 8 | 0 | 0 | 0 | 8 |
| Excel · LibreOffice Calc | 10 | 0 | 0 | 0 | 10 |
| Desktop(G10 분리) | 2 | 0 | 0 | 0 | 2 |
| **합계** | **28** | **0** | **0** | **0** | **28** |

- 구조 계층 검증(Open XML SDK 오라클·OPC 불변식·재개방 자기검증)은 `docs/release`·`docs/engineering-a`·기존 `qa:ooxml` 증빙이 정본이며, 이 표의 실기 항목을 자동으로 PASS로 올리지 않는다.
- 실기 증빙이 생기기 전까지 `B4`는 **미승격**, `releaseReady: false`, OS 한글 IME·Desktop G10은 **NOT RUN**이다. 실제 Office/LibreOffice에서 열기 실패·복구 경고·데이터 손실이 확인되면 즉시 `FAIL`로 기록하고 Pickle A/PO에 엔진 인계 사항으로 보고한다.
