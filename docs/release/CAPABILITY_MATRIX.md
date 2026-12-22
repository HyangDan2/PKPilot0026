# CAPABILITY MATRIX — R1.2 RC

**PKPilot0026 — Office Standalone** · 생성기 `docs/engineering-a/wo-0006/tools/build-release-docs.ts`
계약 **v1.2.0** (rc-frozen, 2026-12-22) · 함수 **106개** (PPTX 47 · DOCX 38 · XLSX 21)

> 이 문서는 엔진 manifest·capability에서 **생성**된다. 손으로 고치지 말고 생성기를 다시 돌린다.
> `tests/core/gate-a6.test.ts`가 표의 수치·digest를 실제 manifest와 대조한다.

## 1. 엔진 능력 요약

| 포맷 | 소유 | 함수 | 생성(create) | 보존 등급 | 멱등 | 전체 구조 해석 | manifest digest |
| --- | --- | ---: | :---: | --- | :---: | :---: | --- |
| PPTX | Pickle A | 47 | 예 | byte-preserving | 예 | 아니오 | `16458c5dc0a17ab3…` |
| DOCX | Pickle A | 38 | 예 | byte-preserving | 예 | 아니오 | `6527dd9642b03293…` |
| XLSX | Pickle B | 21 | — | part-preserving | 예 | 예 | `4ff7bd03882804f6…` |

보존 등급: `byte-preserving`(변경 파트 밖 바이트 동일) · `part-preserving`(파트 바이트는 달라질 수 있으나 지목하지 않은 객체 보존) · `semantic`(모델링한 의미만 보존).

## 2. 함수 인벤토리

### 2.1 PPTX — 47개

| Function ID | 이름 | 입력 스키마 | 출력 | 보존 | 생성 | 오류 코드 |
| --- | --- | --- | --- | --- | :---: | ---: |
| `pptx.text.set` | 런 텍스트 설정 | `pptx.text.set/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.text.setBatch` | 여러 런 텍스트 설정 | `pptx.text.setBatch/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.text.find` | 텍스트 검색 | `pptx.text.find/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.text.replace` | 텍스트 치환 | `pptx.text.replace/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.slide.inspect` | 슬라이드·도형 조회 | `pptx.slide.inspect/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.slide.add` | 슬라이드 추가 | `pptx.slide.add/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.slide.duplicate` | 슬라이드 복제 | `pptx.slide.duplicate/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.slide.delete` | 슬라이드 삭제 | `pptx.slide.delete/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.slide.move` | 슬라이드 순서 변경 | `pptx.slide.move/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.shape.addTextBox` | 텍스트 상자 추가 | `pptx.shape.addTextBox/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.shape.delete` | 도형 삭제 | `pptx.shape.delete/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.shape.setGeometry` | 도형 위치·크기·회전 | `pptx.shape.setGeometry/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.shape.setText` | 도형 텍스트 설정 | `pptx.shape.setText/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.table.setCellText` | 표 셀 텍스트 설정 | `pptx.table.setCellText/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.table.insertRow` | 표 행 추가 | `pptx.table.insertRow/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.table.deleteRow` | 표 행 삭제 | `pptx.table.deleteRow/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.notes.setText` | 발표자 노트 설정 | `pptx.notes.setText/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.notes.inspect` | 발표자 노트 조회 | `pptx.notes.inspect/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.image.setAltText` | 그림 대체 텍스트 | `pptx.image.setAltText/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.image.replace` | 그림 데이터 교체 | `pptx.image.replace/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.layout.inspect` | 레이아웃·마스터·테마 조회 | `pptx.layout.inspect/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.chart.inspect` | 차트 조회 | `pptx.chart.inspect/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.chart.setSeries` | 차트 시리즈 설정 | `pptx.chart.setSeries/input@1` | ExecutionResult | part-preserving | — | 11 |
| `pptx.chart.setTitle` | 차트 제목 설정 | `pptx.chart.setTitle/input@1` | ExecutionResult | part-preserving | — | 11 |
| `pptx.text.replaceCrossRun` | 런 경계 텍스트 치환 | `pptx.text.replaceCrossRun/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.template.inspect` | 템플릿 토큰 조회 | `pptx.template.inspect/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.template.fill` | 템플릿 토큰 치환 | `pptx.template.fill/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.batch.execute` | 배치 실행 | `pptx.batch.execute/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.transaction.begin` | 트랜잭션 시작 | `pptx.history.state/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.transaction.apply` | 트랜잭션 적용 | `pptx.transaction.apply/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.transaction.commit` | 트랜잭션 커밋 | `pptx.transaction.commit/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.transaction.abort` | 트랜잭션 중단 | `pptx.transaction.commit/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.transaction.status` | 트랜잭션 상태 | `pptx.transaction.status/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.history.undo` | 되돌리기 | `pptx.history.state/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.history.redo` | 다시하기 | `pptx.history.state/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.history.state` | 히스토리 상태 | `pptx.history.state/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.ref.check` | 참조 수명주기 확인 | `pptx.ref.check/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.ref.refresh` | 참조 갱신 | `pptx.ref.check/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.capability.inventory` | Capability 인벤토리 | `pptx.capability.inventory/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.presentation.create` | 프레젠테이션 생성 | `pptx.presentation.create/input@1` | document-bytes | semantic | 예 | 3 |
| `pptx.text.edit` | 문단 문자 범위 편집 | `pptx.text.edit/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.paragraph.insert` | 문단 삽입 | `pptx.paragraph.insert/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.paragraph.split` | 문단 분할 | `pptx.paragraph.split/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.paragraph.merge` | 문단 병합 | `pptx.paragraph.merge/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.shape.setZOrder` | 도형 z-order 조정 | `pptx.shape.setZOrder/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.shape.duplicate` | 도형 복제 | `pptx.shape.duplicate/input@1` | ExecutionResult | byte-preserving | — | 11 |
| `pptx.render.inspect` | 슬라이드 렌더 속성 조회 | `pptx.render.inspect/input@1` | ExecutionResult | byte-preserving | — | 11 |

### 2.2 DOCX — 38개

| Function ID | 이름 | 입력 스키마 | 출력 | 보존 | 생성 | 오류 코드 |
| --- | --- | --- | --- | --- | :---: | ---: |
| `docx.text.set` | 런/표 셀 텍스트 설정 | `docx.text.set/input@2` | ExecutionResult | byte-preserving | — | 10 |
| `docx.paragraph.list` | 문단 조회 | `docx.paragraph.list/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.paragraph.insert` | 문단 추가 | `docx.paragraph.insert/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.paragraph.delete` | 문단 삭제 | `docx.paragraph.delete/input@2` | ExecutionResult | byte-preserving | — | 10 |
| `docx.paragraph.setText` | 문단 텍스트 설정 | `docx.paragraph.setText/input@2` | ExecutionResult | byte-preserving | — | 10 |
| `docx.section.inspect` | 섹션 조회 | `docx.section.inspect/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.section.setPage` | 섹션 페이지 설정 | `docx.section.setPage/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.table.setCellText` | 표 셀 텍스트 설정 | `docx.table.setCellText/input@2` | ExecutionResult | byte-preserving | — | 10 |
| `docx.table.insertRow` | 표 행 추가 | `docx.table.insertRow/input@2` | ExecutionResult | byte-preserving | — | 10 |
| `docx.table.deleteRow` | 표 행 삭제 | `docx.table.deleteRow/input@2` | ExecutionResult | byte-preserving | — | 10 |
| `docx.headerFooter.inspect` | 머리글·바닥글 조회 | `docx.headerFooter.inspect/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.headerFooter.setText` | 머리글·바닥글 텍스트 설정 | `docx.headerFooter.setText/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.image.inspect` | 그림 조회 | `docx.image.inspect/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.image.replace` | 그림 데이터 교체 | `docx.image.replace/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.headerFooter.create` | 머리글·바닥글 생성 | `docx.headerFooter.create/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.headerFooter.remove` | 머리글·바닥글 참조 제거 | `docx.headerFooter.remove/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.section.setColumns` | 섹션 다단 설정 | `docx.section.setColumns/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.section.setPageNumbering` | 페이지 번호 설정 | `docx.section.setPageNumbering/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.template.inspect` | 템플릿 토큰 조회 | `docx.template.inspect/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.template.fill` | 템플릿 토큰 치환 | `docx.template.fill/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.text.replaceCrossRun` | 런 경계 텍스트 치환 | `docx.text.replaceCrossRun/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.batch.execute` | 배치 실행 | `docx.batch.execute/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.transaction.begin` | 트랜잭션 시작 | `docx.history.state/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.transaction.apply` | 트랜잭션 적용 | `docx.transaction.apply/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.transaction.commit` | 트랜잭션 커밋 | `docx.transaction.commit/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.transaction.abort` | 트랜잭션 중단 | `docx.transaction.commit/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.transaction.status` | 트랜잭션 상태 | `docx.transaction.status/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.history.undo` | 되돌리기 | `docx.history.state/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.history.redo` | 다시하기 | `docx.history.state/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.history.state` | 히스토리 상태 | `docx.history.state/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.ref.check` | 참조 수명주기 확인 | `docx.ref.check/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.ref.refresh` | 참조 갱신 | `docx.ref.check/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.capability.inventory` | Capability 인벤토리 | `docx.capability.inventory/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.document.create` | 문서 생성 | `docx.document.create/input@1` | document-bytes | semantic | 예 | 3 |
| `docx.text.edit` | 문단 문자 범위 편집 | `docx.text.edit/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.paragraph.split` | 문단 분할 | `docx.paragraph.split/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.paragraph.merge` | 문단 병합 | `docx.paragraph.merge/input@1` | ExecutionResult | byte-preserving | — | 10 |
| `docx.render.inspect` | 문서 렌더 속성 조회 | `docx.render.inspect/input@1` | ExecutionResult | byte-preserving | — | 10 |

### 2.3 XLSX — 21개 (Pickle B)

| Function ID | 이름 | 입력 스키마 | 출력 | 보존 | 생성 | 오류 코드 |
| --- | --- | --- | --- | --- | :---: | ---: |
| `xlsx.sheet.list` | 시트 목록 | `xlsx.sheet.list/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.sheet.read` | 시트 읽기 | `xlsx.sheet.read/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.cell.set` | 셀 값 설정 | `xlsx.cell.set/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.range.set` | 범위 값 설정 | `xlsx.range.set/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.range.clear` | 범위 지우기 | `xlsx.range.clear/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.range.style` | 범위 서식 설정 | `xlsx.range.style/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.range.merge` | 셀 병합 | `xlsx.range.merge/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.range.unmerge` | 병합 해제 | `xlsx.range.unmerge/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.sheet.add` | 시트 추가 | `xlsx.sheet.add/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.sheet.rename` | 시트 이름 변경 | `xlsx.sheet.rename/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.sheet.remove` | 시트 삭제 | `xlsx.sheet.remove/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.history.undo` | 되돌리기 | `xlsx.history.undo/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.history.redo` | 다시하기 | `xlsx.history.redo/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.history.state` | 히스토리 상태 | `xlsx.history.state/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.transaction.begin` | 트랜잭션 시작 | `xlsx.transaction.begin/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.transaction.apply` | 트랜잭션 적용 | `xlsx.transaction.apply/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.transaction.commit` | 트랜잭션 커밋 | `xlsx.transaction.commit/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.transaction.abort` | 트랜잭션 중단 | `xlsx.transaction.abort/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.transaction.status` | 트랜잭션 상태 | `xlsx.transaction.status/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.batch.execute` | 배치 실행 | `xlsx.batch.execute/input@1` | ExecutionResult | part-preserving | — | 11 |
| `xlsx.styles.compact` | 스타일 시트 정리 | `xlsx.styles.compact/input@1` | ExecutionResult | part-preserving | — | 11 |

XLSX 엔진은 `ExecutionResult`·`PartStore`·`DocumentRevision`·`ObjectIdentity`를 공용 계약으로 쓰고, 함수 카탈로그(`XLSX_FUNCTIONS` 20개)와 `XLSX_MANIFEST`는 `@pkpilot0026/contracts`·`@pkpilot0026/core`가 정본이다(CC-08). 계약 호환성 실측: `evidence/xlsx-contract.json`(G04).

## 3. 미지원 기능 (엔진이 스스로 보고)

### PPTX — 정책 `preserve-and-report`

| 기능 | 처리 |
| --- | --- |
| `chart.part` | preserved-untouched — 차트 편집은 대상 차트 파트만 쓴다 |
| `chart.embeddedWorkbook` | preserved-untouched — 임베디드 워크북 바이트는 보존(캐시만 갱신) |
| `media.image` | preserved-untouched |
| `theme.master.layout` | preserved-untouched — 슬라이드 마스터·테마·레이아웃 파트 바이트 보존 |
| `customXml.item` | preserved-untouched |
| `macro.vbaProject` | preserved-untouched — 실행하지 않고 식별만 한다 |
| `signature.part` | preserved-untouched — _xmlsignatures는 건드리지 않는다 |
| `chart.embeddedWorkbookSync` | known(보존 후 보고) |
| `shape.fill` | known(보존 후 보고) |
| `animation.timeline` | known(보존 후 보고) |
| `smartArt` | known(보존 후 보고) |
| `embedded.ole` | known(보존 후 보고) |
| `layout.utilityPlaceholderMaterialization` | known(보존 후 보고) |
| `slide.noteImage` | known(보존 후 보고) |
| `encrypted.package` | known(보존 후 보고) |

### DOCX — 정책 `preserve-and-report`

| 기능 | 처리 |
| --- | --- |
| `style.definition` | preserved-untouched |
| `numbering.definition` | preserved-untouched |
| `media.image` | preserved-untouched |
| `footnote.text` | preserved-untouched |
| `theme.part` | preserved-untouched |
| `customXml.item` | preserved-untouched |
| `macro.vbaProject` | preserved-untouched — 실행하지 않고 식별만 한다 |
| `style.edit` | known(보존 후 보고) |
| `numbering.edit` | known(보존 후 보고) |
| `table.column` | known(보존 후 보고) |
| `footnote.edit` | known(보존 후 보고) |
| `comment.text` | known(보존 후 보고) |
| `formField.edit` | known(보존 후 보고) |
| `headerFooter.utilityField` | known(보존 후 보고) |
| `document.protection` | known(보존 후 보고) |

### XLSX — 정책 `preserve-and-report`

| 기능 | 처리 |
| --- | --- |
| `theme.master` | preserved-untouched |
| `chart.part` | preserved-untouched |
| `chart.embeddedWorkbook` | preserved-untouched |
| `media.image` | preserved-untouched |
| `customXml.item` | preserved-untouched |
| `macro.vbaProject` | preserved-untouched — 실행하지 않고 식별만 한다 |
| `conditionalFormatting` | preserved-untouched — 시트 파트 외과 패치로 보존 |
| `dataValidation` | preserved-untouched — 시트 파트 외과 패치로 보존 |
| `chart.seriesData` | known(편집 시 보존·보고) |
| `notes.text` | known(편집 시 보존·보고) |
| `pivotTable` | known(편집 시 보존·보고) |
| `autofilter.definition` | known(편집 시 보존·보고) |
| `definedName.formula` | known(편집 시 보존·보고) |
| `notes.edit` | known(편집 시 보존·보고) |
| `calcChain` | known(편집 시 보존·보고) |
| `externalLink` | known(편집 시 보존·보고) |
| `sheet.formulaReference` | known(편집 시 보존·보고) |
| `sheet.orphanedParts` | known(편집 시 보존·보고) |
| `table.headerCell` | known(편집 시 보존·보고) |

## 4. 오류 계약 (11종)

| 코드 | 복구 가능 | 실패 시 문서 무변경 | 의미 |
| --- | :---: | :---: | --- |
| `INVALID_PACKAGE` | 아니오 | 예 | ZIP/OPC 구조가 깨졌거나 필수 파트가 없다. |
| `INVALID_REQUEST` | 예 | 예 | 요청이 입력 JSON Schema를 만족하지 않는다. |
| `PART_NOT_FOUND` | 예 | 예 | 지목한 파트가 이 패키지에 없다. |
| `TARGET_NOT_FOUND` | 예 | 예 | 로케이터가 해당 리비전에서 객체를 찾지 못했다. |
| `AMBIGUOUS_TARGET` | 예 | 예 | 로케이터가 둘 이상을 가리킨다. 구분 필드를 추가해야 한다. |
| `UNSUPPORTED_VALUE` | 예 | 예 | 값을 OOXML로 표현할 수 없다(예: 제어 문자, 길이 초과). |
| `UNSUPPORTED_FEATURE` | 아니오 | 예 | 이 엔진 버전이 모델링하지 않는 기능이 필요하다. |
| `BATCH_CONFLICT` | 예 | 예 | 배치 안의 두 명령이 같은 객체(또는 같은 파트)를 건드린다. |
| `STALE_REVISION` | 예 | 예 | 호출자가 읽은 뒤 문서나 객체가 바뀌었다. |
| `LIMIT_EXCEEDED` | 아니오 | 예 | 페이로드·파트 수·크기 한도를 넘었다. |
| `INTERNAL` | 아니오 | 예 | 엔진 내부 실패. 패키지는 롤백되고 그대로 보고된다. |

런타임 계층 오류는 따로 있다: `RUNTIME_IO_NOT_FOUND` · `RUNTIME_IO_DENIED` · `RUNTIME_IO_INVALID` · `RUNTIME_INVALID_CONTAINER` · `RUNTIME_UNSUPPORTED_FORMAT` · `RUNTIME_UNAVAILABLE` · `RUNTIME_INTERNAL`.

## 5. 런타임 어댑터

| 런타임 | 소유 | 표면 | 패리티 |
| --- | --- | --- | --- |
| browser | pickle-a | RuntimeAdapter(io: null) + File API | chromium-page · chromium-worker |
| node | pickle-a | @pkpilot0026/node-adapter (readPath·writePath) | node |
| tauri-webview | pickle-b | apps/desktop(Tauri WebView) — 패키징·파일 접근 패리티 PASS, GUI 실행 NOT RUN | G10 PENDING_B |
| mcp-adapter | pickle-a | adapters/mcp (도구 기술자 83개, 서버는 R2.0) | — |

## 6. 적합성 검사 (Conformance)

| ID | 검사 | 증거 |
| --- | --- | --- |
| CC-01 | 정체성은 명시적이다 — 모든 명령은 documentId·revision과 ObjectIdentity를 지목한다. "현재 문서"라는 암묵적 대상은 없다. | `tests/core/gate-a6.test.ts` |
| CC-02 | 쓰기 전 스키마 검증 — 요청은 입력 JSON Schema로 검증되고, 위반 시 파트를 한 바이트도 쓰지 않는다. | `tests/core/gate-a6.test.ts` |
| CC-03 | 바이트 보존 성공 — meta.changedParts 밖의 파트는 입력 패키지와 바이트 동일하다. | `tests/core/gate-a6.test.ts` |
| CC-04 | 미지원 기능은 살아남는다 — meta.unsupported가 보존된 기능을 나열하며, 삭제·재작성된 것은 없다. | `tests/core/gate-a6.test.ts` |
| CC-05 | 리비전은 콘텐츠 주소다 — revisionAfter는 내보낸 바이트의 sha256과 같고, 실제 변경 뒤 revisionBefore와 다르다. | `tests/core/gate-a6.test.ts` |
| CC-06 | 실패는 무변경이다 — !ok일 때 내보낸 바이트는 입력 바이트와 같다(부분 쓰기 없음). | `tests/core/gate-a6.test.ts` |
| CC-07 | 배치는 원자적이다 — all-or-nothing 배치는 한 명령이라도 실패하면 문서를 바꾸지 않고, 같은 객체 중복은 BATCH_CONFLICT다. | `tests/core/gate-a6.test.ts` |
| CC-08 | 엔진 간 동일 계약 — XLSX 명령도 PPTX/DOCX와 같은 PartStore·ExecutionResult·정체성·리비전 타입을 쓴다. | `tests/core/gate-a6.test.ts` |
| CC-09 | 배치는 선언한 원자성을 지킨다 — all-or-nothing 배치는 한 명령이라도 실패하면 커밋 전 파트·리비전을 복원하고, 건너뛴 명령을 skipped로 보고한다. | `tests/core/gate-a6.test.ts` |
| CC-10 | 트랜잭션은 실패를 삼키지 않는다 — apply 실패는 ok:false로 돌려주고 기존 스테이징을 훼손하지 않는다. commit은 성공한 변경만 반영하며 abort는 시작 상태를 복원한다. | `tests/core/gate-a6.test.ts` |
| CC-11 | Undo/Redo는 유효한 상태를 복원한다 — undo 뒤 내보낸 바이트·리비전·파트가 직전 커밋 상태와 같고, redo가 그 상태를 다시 만든다. | `tests/core/gate-a6.test.ts` |
| CC-12 | 참조 수명주기는 명시적이다 — ref.check는 valid/moved/invalidated 중 하나를 돌려주며, invalidated를 found:true로 바꾸지 않는다. moved는 canonicalRef를 준다. | `tests/core/gate-a6.test.ts` |
| CC-13 | 명령 결과는 공용 봉투다 — CommandResult는 id·command·label·status·startedAt·finishedAt·durationMs·summary·data·warnings를 갖고, 실패는 status:error + error.code다. | `tests/core/gate-a6.test.ts` |

