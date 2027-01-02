# R2.0 Office MCP 도구 전수 인벤토리

- 계약: **Contract v1.3.0** (118함수 = PPTX 51 · DOCX 42 · XLSX 25) + 모듈 생명주기 6도구 = **124도구**
- 모듈: `office@2.0.0` · 도구 manifest v1.0.0
- 도구 목록 다이제스트(`officeToolListJson().digest`): `3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a`
- 생성기: `docs/engineering-a/wo-r20-a/tools/build-tool-inventory.ts` (원천: `packages/office-mcp-module/src/registry.ts`)
- 단일 정본: 도구 이름·결과 스키마·오류 코드·버전·효과 분류·기본 권한 전부 `registry.ts` + `policy.ts` + `errors.ts`에서만 나온다.

## 요약

| 구분 | 도구 수 | read | validate | mutation | create | delete | session |
| --- | --- | --- | --- | --- | --- | --- | --- |
| PPTX | 51 | 12 | 0 | 35 | 1 | 3 | 0 |
| DOCX | 42 | 11 | 0 | 26 | 1 | 4 | 0 |
| XLSX | 25 | 4 | 0 | 17 | 0 | 4 | 0 |
| lifecycle (모듈 도구) | 6 | 2 | 1 | 1 | 1 | 0 | 1 |
| **합계** | **124** | **29** | **1** | **79** | **3** | **11** | **1** |

효과 → 기본 권한: `read`/`validate`/`session` → `allow`, `mutation`/`create` → `ask`(host 승인 훅), `delete` → `deny`.
`external-send`·미등록 capability는 도구로 노출하지 않으며 항상 `deny`다.

## 도구 이름 규칙

- frozen `MCPilot0001`의 `TOOL_NAME_PATTERN`은 `^[a-zA-Z0-9_-]{1,64}$`로 점(`.`)을 허용하지 않는다.
- 따라서 **기계적 단일 투영** `toolName = functionId.replaceAll('.', '_')`만 적용한다(예: `pptx.text.set` → `pptx_text_set`).
  118함수 모두 1:1 유일 투영이며 별칭·중복 도구는 없다. 원본 `functionId`는 도구 설명·`functionId` 필드·결과 `meta.functionId`에 그대로 남는다.
- 엔진 도구 입력은 봉투 `{ documentId, input, expectedRevision?, includeDocument? }`이고 `input` 서브스키마는 manifest 입력 스키마 **그 객체 그대로**다.
  `outputSchema`는 manifest 출력 스키마와 깊은 동등이며, 성공 `structuredContent`는 그 스키마를 통과한다(실패는 `isError:true` + 구조화 JSON content).

## 생명주기 도구 6개

| 도구 이름 | 효과 | 기본 권한 | 문서 필요 | 설명 |
| --- | --- | --- | --- | --- |
| `office_document_close` | session | allow | 예 | 문서 닫기 |
| `office_document_create` | create | ask | 아니오 | 문서 생성 |
| `office_document_list` | read | allow | 아니오 | 세션 문서 목록 |
| `office_document_open` | read | allow | 아니오 | 문서 열기 |
| `office_document_save` | mutation | ask | 예 | 문서 저장 |
| `office_document_validate` | validate | allow | 예 | 문서 검증 |

## 형식별 전수 목록

### PPTX (51함수)

| functionId | 도구 이름 | 효과 | 권한 | 보존 등급 | creates | idempotent | 입력 스키마 id | input digest(앞 12) | output digest(앞 12) |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `pptx.batch.execute` | `pptx_batch_execute` | mutation | ask | byte-preserving | false | null | `pptx.batch.execute/input@1` | 5d8b44e00765 | 57c0991a483c |
| `pptx.capability.inventory` | `pptx_capability_inventory` | read | allow | byte-preserving | false | null | `pptx.capability.inventory/input@1` | aa5ef779c7d6 | 57c0991a483c |
| `pptx.chart.inspect` | `pptx_chart_inspect` | read | allow | byte-preserving | false | null | `pptx.chart.inspect/input@1` | 1594f0da8219 | 57c0991a483c |
| `pptx.chart.setSeries` | `pptx_chart_setSeries` | mutation | ask | part-preserving | false | null | `pptx.chart.setSeries/input@1` | cd417118d165 | 57c0991a483c |
| `pptx.chart.setTitle` | `pptx_chart_setTitle` | mutation | ask | part-preserving | false | null | `pptx.chart.setTitle/input@1` | ed5e990ecfa5 | 57c0991a483c |
| `pptx.history.redo` | `pptx_history_redo` | mutation | ask | byte-preserving | false | null | `pptx.history.state/input@1` | 7545661c6bf8 | 57c0991a483c |
| `pptx.history.state` | `pptx_history_state` | read | allow | byte-preserving | false | null | `pptx.history.state/input@1` | a06d92060ec3 | 57c0991a483c |
| `pptx.history.undo` | `pptx_history_undo` | mutation | ask | byte-preserving | false | null | `pptx.history.state/input@1` | c89fe03829bc | 57c0991a483c |
| `pptx.image.replace` | `pptx_image_replace` | mutation | ask | byte-preserving | false | null | `pptx.image.replace/input@1` | 31addb3abb9b | 57c0991a483c |
| `pptx.image.setAltText` | `pptx_image_setAltText` | mutation | ask | byte-preserving | false | null | `pptx.image.setAltText/input@1` | 1441be86b688 | 57c0991a483c |
| `pptx.layout.inspect` | `pptx_layout_inspect` | read | allow | byte-preserving | false | null | `pptx.layout.inspect/input@1` | ae3eb3473725 | 57c0991a483c |
| `pptx.notes.inspect` | `pptx_notes_inspect` | read | allow | byte-preserving | false | null | `pptx.notes.inspect/input@1` | 736311d98573 | 57c0991a483c |
| `pptx.notes.setText` | `pptx_notes_setText` | mutation | ask | byte-preserving | false | null | `pptx.notes.setText/input@1` | dcc2a45c3e7c | 57c0991a483c |
| `pptx.paragraph.insert` | `pptx_paragraph_insert` | mutation | ask | byte-preserving | false | null | `pptx.paragraph.insert/input@1` | d9fe5ababf56 | 0b57a0814540 |
| `pptx.paragraph.merge` | `pptx_paragraph_merge` | mutation | ask | byte-preserving | false | null | `pptx.paragraph.merge/input@1` | daf84bf760fc | 489555d34db3 |
| `pptx.paragraph.split` | `pptx_paragraph_split` | mutation | ask | byte-preserving | false | null | `pptx.paragraph.split/input@1` | 5902fa45f539 | 754690484e55 |
| `pptx.presentation.create` | `pptx_presentation_create` | create | ask | semantic | true | null | `pptx.presentation.create/input@1` | d40eb9832c2f | d38c145208e3 |
| `pptx.ref.check` | `pptx_ref_check` | read | allow | byte-preserving | false | null | `pptx.ref.check/input@1` | 382a9c32a734 | 57c0991a483c |
| `pptx.ref.refresh` | `pptx_ref_refresh` | read | allow | byte-preserving | false | null | `pptx.ref.check/input@1` | 7cc400c71dbe | 57c0991a483c |
| `pptx.render.inspect` | `pptx_render_inspect` | read | allow | byte-preserving | false | null | `pptx.render.inspect/input@1` | a4f5423fa0b6 | 1bf3d347a001 |
| `pptx.shape.add` | `pptx_shape_add` | mutation | ask | byte-preserving | false | null | `pptx.shape.add/input@1` | 0d163c58b0e7 | 57c0991a483c |
| `pptx.shape.addTextBox` | `pptx_shape_addTextBox` | mutation | ask | byte-preserving | false | null | `pptx.shape.addTextBox/input@1` | 3e2bc337f9e1 | 57c0991a483c |
| `pptx.shape.delete` | `pptx_shape_delete` | delete | deny | byte-preserving | false | null | `pptx.shape.delete/input@1` | 27b8850c4a49 | 57c0991a483c |
| `pptx.shape.duplicate` | `pptx_shape_duplicate` | mutation | ask | byte-preserving | false | null | `pptx.shape.duplicate/input@1` | 937c554cccd8 | 2b442825aadd |
| `pptx.shape.setFill` | `pptx_shape_setFill` | mutation | ask | byte-preserving | false | null | `pptx.shape.setFill/input@1` | 5d9a37d631dc | 57c0991a483c |
| `pptx.shape.setGeometry` | `pptx_shape_setGeometry` | mutation | ask | byte-preserving | false | null | `pptx.shape.setGeometry/input@1` | b40c211cb3d5 | 57c0991a483c |
| `pptx.shape.setLine` | `pptx_shape_setLine` | mutation | ask | byte-preserving | false | null | `pptx.shape.setLine/input@1` | 09c2feb7dab7 | 57c0991a483c |
| `pptx.shape.setText` | `pptx_shape_setText` | mutation | ask | byte-preserving | false | null | `pptx.shape.setText/input@1` | 487fdfc4247f | 57c0991a483c |
| `pptx.shape.setZOrder` | `pptx_shape_setZOrder` | mutation | ask | byte-preserving | false | null | `pptx.shape.setZOrder/input@1` | 978c3fec44df | 3bfbe22b7ebd |
| `pptx.slide.add` | `pptx_slide_add` | mutation | ask | byte-preserving | false | null | `pptx.slide.add/input@1` | 6cf050f3a918 | 57c0991a483c |
| `pptx.slide.delete` | `pptx_slide_delete` | delete | deny | byte-preserving | false | null | `pptx.slide.delete/input@1` | e6ba70169e56 | 57c0991a483c |
| `pptx.slide.duplicate` | `pptx_slide_duplicate` | mutation | ask | byte-preserving | false | null | `pptx.slide.duplicate/input@1` | 93cf72397ba8 | 57c0991a483c |
| `pptx.slide.inspect` | `pptx_slide_inspect` | read | allow | byte-preserving | false | null | `pptx.slide.inspect/input@1` | c5eca826d588 | 51bce3ce7d56 |
| `pptx.slide.move` | `pptx_slide_move` | mutation | ask | byte-preserving | false | null | `pptx.slide.move/input@1` | 4115c72542c2 | 57c0991a483c |
| `pptx.table.deleteRow` | `pptx_table_deleteRow` | delete | deny | byte-preserving | false | null | `pptx.table.deleteRow/input@1` | bb9bf18ba4f8 | 57c0991a483c |
| `pptx.table.insertRow` | `pptx_table_insertRow` | mutation | ask | byte-preserving | false | null | `pptx.table.insertRow/input@1` | 0b10ff20ac2a | 57c0991a483c |
| `pptx.table.setCellText` | `pptx_table_setCellText` | mutation | ask | byte-preserving | false | null | `pptx.table.setCellText/input@1` | 1a5393a013f5 | 57c0991a483c |
| `pptx.template.fill` | `pptx_template_fill` | mutation | ask | byte-preserving | false | null | `pptx.template.fill/input@1` | fd0e5f963659 | 57c0991a483c |
| `pptx.template.inspect` | `pptx_template_inspect` | read | allow | byte-preserving | false | null | `pptx.template.inspect/input@1` | 23d58755812d | 57c0991a483c |
| `pptx.text.edit` | `pptx_text_edit` | mutation | ask | byte-preserving | false | null | `pptx.text.edit/input@1` | 69cb9373a58c | 4cd9ba9f6562 |
| `pptx.text.find` | `pptx_text_find` | read | allow | byte-preserving | false | null | `pptx.text.find/input@1` | 6b9b70ab82a4 | bc24cd3f7525 |
| `pptx.text.format` | `pptx_text_format` | mutation | ask | byte-preserving | false | null | `pptx.text.format/input@1` | cf95b318d55c | 57c0991a483c |
| `pptx.text.replace` | `pptx_text_replace` | mutation | ask | byte-preserving | false | null | `pptx.text.replace/input@1` | bfba2ea6fc84 | b9967995377a |
| `pptx.text.replaceCrossRun` | `pptx_text_replaceCrossRun` | mutation | ask | byte-preserving | false | null | `pptx.text.replaceCrossRun/input@1` | 28d0e071aa6d | 57c0991a483c |
| `pptx.text.set` | `pptx_text_set` | mutation | ask | byte-preserving | false | null | `pptx.text.set/input@1` | b1bb68ecc2f8 | 0e508b9ca486 |
| `pptx.text.setBatch` | `pptx_text_setBatch` | mutation | ask | byte-preserving | false | null | `pptx.text.setBatch/input@1` | 31852032b886 | 57c0991a483c |
| `pptx.transaction.abort` | `pptx_transaction_abort` | mutation | ask | byte-preserving | false | null | `pptx.transaction.commit/input@1` | 02715226b2ab | 57c0991a483c |
| `pptx.transaction.apply` | `pptx_transaction_apply` | mutation | ask | byte-preserving | false | null | `pptx.transaction.apply/input@1` | d142cf8078bd | 57c0991a483c |
| `pptx.transaction.begin` | `pptx_transaction_begin` | mutation | ask | byte-preserving | false | null | `pptx.history.state/input@1` | ff203abf4219 | 57c0991a483c |
| `pptx.transaction.commit` | `pptx_transaction_commit` | mutation | ask | byte-preserving | false | null | `pptx.transaction.commit/input@1` | 2fba33cc370a | 57c0991a483c |
| `pptx.transaction.status` | `pptx_transaction_status` | read | allow | byte-preserving | false | null | `pptx.transaction.status/input@1` | 5c66f2f84aa2 | 57c0991a483c |

### DOCX (42함수)

| functionId | 도구 이름 | 효과 | 권한 | 보존 등급 | creates | idempotent | 입력 스키마 id | input digest(앞 12) | output digest(앞 12) |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `docx.batch.execute` | `docx_batch_execute` | mutation | ask | byte-preserving | false | null | `docx.batch.execute/input@1` | 4a2f1691a558 | 57c0991a483c |
| `docx.capability.inventory` | `docx_capability_inventory` | read | allow | byte-preserving | false | null | `docx.capability.inventory/input@1` | acebd33ad731 | 57c0991a483c |
| `docx.document.create` | `docx_document_create` | create | ask | semantic | true | null | `docx.document.create/input@1` | 05697f5b4e83 | 5afa0175cefc |
| `docx.headerFooter.create` | `docx_headerFooter_create` | mutation | ask | byte-preserving | false | null | `docx.headerFooter.create/input@1` | 7adb96cf083c | 57c0991a483c |
| `docx.headerFooter.inspect` | `docx_headerFooter_inspect` | read | allow | byte-preserving | false | null | `docx.headerFooter.inspect/input@1` | 5f435471cc55 | 57c0991a483c |
| `docx.headerFooter.remove` | `docx_headerFooter_remove` | delete | deny | byte-preserving | false | null | `docx.headerFooter.remove/input@1` | 82688d0c8db8 | 57c0991a483c |
| `docx.headerFooter.setText` | `docx_headerFooter_setText` | mutation | ask | byte-preserving | false | null | `docx.headerFooter.setText/input@1` | 66e365448c4d | 57c0991a483c |
| `docx.history.redo` | `docx_history_redo` | mutation | ask | byte-preserving | false | null | `docx.history.state/input@1` | 83cdc7354b39 | 57c0991a483c |
| `docx.history.state` | `docx_history_state` | read | allow | byte-preserving | false | null | `docx.history.state/input@1` | 34aac95dab27 | 57c0991a483c |
| `docx.history.undo` | `docx_history_undo` | mutation | ask | byte-preserving | false | null | `docx.history.state/input@1` | 9fe4369e08b8 | 57c0991a483c |
| `docx.image.inspect` | `docx_image_inspect` | read | allow | byte-preserving | false | null | `docx.image.inspect/input@1` | 3d4b0deaa4e5 | 57c0991a483c |
| `docx.image.replace` | `docx_image_replace` | mutation | ask | byte-preserving | false | null | `docx.image.replace/input@1` | a15059dea79a | 57c0991a483c |
| `docx.pageBreak.insert` | `docx_pageBreak_insert` | mutation | ask | byte-preserving | false | null | `docx.pageBreak.insert/input@1` | 5df5b03b1631 | 57c0991a483c |
| `docx.paragraph.delete` | `docx_paragraph_delete` | delete | deny | byte-preserving | false | null | `docx.paragraph.delete/input@2` | df457248dbe9 | 57c0991a483c |
| `docx.paragraph.format` | `docx_paragraph_format` | mutation | ask | byte-preserving | false | null | `docx.paragraph.format/input@1` | bc3370a120ad | 57c0991a483c |
| `docx.paragraph.insert` | `docx_paragraph_insert` | mutation | ask | byte-preserving | false | null | `docx.paragraph.insert/input@1` | 8354d8775b6a | 57c0991a483c |
| `docx.paragraph.list` | `docx_paragraph_list` | read | allow | byte-preserving | false | null | `docx.paragraph.list/input@1` | 20315f549640 | 57c0991a483c |
| `docx.paragraph.merge` | `docx_paragraph_merge` | mutation | ask | byte-preserving | false | null | `docx.paragraph.merge/input@1` | 5f62d7f1c3d3 | 4ac16ae1c833 |
| `docx.paragraph.setText` | `docx_paragraph_setText` | mutation | ask | byte-preserving | false | null | `docx.paragraph.setText/input@2` | b545c9f8f523 | 57c0991a483c |
| `docx.paragraph.split` | `docx_paragraph_split` | mutation | ask | byte-preserving | false | null | `docx.paragraph.split/input@1` | 22614f9b2389 | 070f0754c842 |
| `docx.ref.check` | `docx_ref_check` | read | allow | byte-preserving | false | null | `docx.ref.check/input@1` | b820947fb160 | 57c0991a483c |
| `docx.ref.refresh` | `docx_ref_refresh` | read | allow | byte-preserving | false | null | `docx.ref.check/input@1` | e5bd33058e53 | 57c0991a483c |
| `docx.render.inspect` | `docx_render_inspect` | read | allow | byte-preserving | false | null | `docx.render.inspect/input@1` | 2547c36fe19e | 74226eea1c64 |
| `docx.section.inspect` | `docx_section_inspect` | read | allow | byte-preserving | false | null | `docx.section.inspect/input@1` | f668f06131e2 | 57c0991a483c |
| `docx.section.setColumns` | `docx_section_setColumns` | mutation | ask | byte-preserving | false | null | `docx.section.setColumns/input@1` | d9f804490200 | 57c0991a483c |
| `docx.section.setPage` | `docx_section_setPage` | mutation | ask | byte-preserving | false | null | `docx.section.setPage/input@1` | c087bd12c491 | 57c0991a483c |
| `docx.section.setPageNumbering` | `docx_section_setPageNumbering` | mutation | ask | byte-preserving | false | null | `docx.section.setPageNumbering/input@1` | 58387099816c | 57c0991a483c |
| `docx.table.deleteColumn` | `docx_table_deleteColumn` | delete | deny | byte-preserving | false | null | `docx.table.deleteColumn/input@1` | f32b2124324c | 57c0991a483c |
| `docx.table.deleteRow` | `docx_table_deleteRow` | delete | deny | byte-preserving | false | null | `docx.table.deleteRow/input@2` | a91f8060cf93 | 57c0991a483c |
| `docx.table.insertColumn` | `docx_table_insertColumn` | mutation | ask | byte-preserving | false | null | `docx.table.insertColumn/input@1` | 3144d46520c0 | 57c0991a483c |
| `docx.table.insertRow` | `docx_table_insertRow` | mutation | ask | byte-preserving | false | null | `docx.table.insertRow/input@2` | 37af8f91004a | 57c0991a483c |
| `docx.table.setCellText` | `docx_table_setCellText` | mutation | ask | byte-preserving | false | null | `docx.table.setCellText/input@2` | ce6b1bfc185f | 57c0991a483c |
| `docx.template.fill` | `docx_template_fill` | mutation | ask | byte-preserving | false | null | `docx.template.fill/input@1` | fab03a1f7165 | 57c0991a483c |
| `docx.template.inspect` | `docx_template_inspect` | read | allow | byte-preserving | false | null | `docx.template.inspect/input@1` | 5157597baa29 | 57c0991a483c |
| `docx.text.edit` | `docx_text_edit` | mutation | ask | byte-preserving | false | null | `docx.text.edit/input@1` | 6a4e0388d9ee | 22079b854fae |
| `docx.text.replaceCrossRun` | `docx_text_replaceCrossRun` | mutation | ask | byte-preserving | false | null | `docx.text.replaceCrossRun/input@1` | 3b621c4ec686 | 57c0991a483c |
| `docx.text.set` | `docx_text_set` | mutation | ask | byte-preserving | false | null | `docx.text.set/input@2` | e1e860c4b745 | c9b39cb082d2 |
| `docx.transaction.abort` | `docx_transaction_abort` | mutation | ask | byte-preserving | false | null | `docx.transaction.commit/input@1` | e621520bce9f | 57c0991a483c |
| `docx.transaction.apply` | `docx_transaction_apply` | mutation | ask | byte-preserving | false | null | `docx.transaction.apply/input@1` | 61fad589ab47 | 57c0991a483c |
| `docx.transaction.begin` | `docx_transaction_begin` | mutation | ask | byte-preserving | false | null | `docx.history.state/input@1` | 58dff817bb11 | 57c0991a483c |
| `docx.transaction.commit` | `docx_transaction_commit` | mutation | ask | byte-preserving | false | null | `docx.transaction.commit/input@1` | 53f5b061ce8d | 57c0991a483c |
| `docx.transaction.status` | `docx_transaction_status` | read | allow | byte-preserving | false | null | `docx.transaction.status/input@1` | b9ec5b295ea6 | 57c0991a483c |

### XLSX (25함수)

| functionId | 도구 이름 | 효과 | 권한 | 보존 등급 | creates | idempotent | 입력 스키마 id | input digest(앞 12) | output digest(앞 12) |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `xlsx.batch.execute` | `xlsx_batch_execute` | mutation | ask | part-preserving | false | null | `xlsx.batch.execute/input@1` | aa8636663a74 | 74adad7e04a3 |
| `xlsx.cell.set` | `xlsx_cell_set` | mutation | ask | part-preserving | false | null | `xlsx.cell.set/input@1` | f2e1a117e53b | 45b5c272c2ac |
| `xlsx.cols.delete` | `xlsx_cols_delete` | delete | deny | part-preserving | false | null | `xlsx.cols.delete/input@1` | 10a1a819064f | fa5c70d75154 |
| `xlsx.cols.insert` | `xlsx_cols_insert` | mutation | ask | part-preserving | false | null | `xlsx.cols.insert/input@1` | 74040799e2e2 | fa5c70d75154 |
| `xlsx.history.redo` | `xlsx_history_redo` | mutation | ask | part-preserving | false | null | `xlsx.history.redo/input@1` | 255c8733df54 | c01ddec118d0 |
| `xlsx.history.state` | `xlsx_history_state` | read | allow | part-preserving | false | null | `xlsx.history.state/input@1` | abd7ce8a9c1e | 0e17e419bd53 |
| `xlsx.history.undo` | `xlsx_history_undo` | mutation | ask | part-preserving | false | null | `xlsx.history.undo/input@1` | 710ed16a699c | c01ddec118d0 |
| `xlsx.range.clear` | `xlsx_range_clear` | delete | deny | part-preserving | false | null | `xlsx.range.clear/input@1` | f1558c22256f | 115f63bb1e7f |
| `xlsx.range.merge` | `xlsx_range_merge` | mutation | ask | part-preserving | false | null | `xlsx.range.merge/input@1` | 138b4636c1fd | 4903a2f9aba4 |
| `xlsx.range.set` | `xlsx_range_set` | mutation | ask | part-preserving | false | null | `xlsx.range.set/input@1` | 7156e831fa63 | bc5d1b43d748 |
| `xlsx.range.style` | `xlsx_range_style` | mutation | ask | part-preserving | false | null | `xlsx.range.style/input@1` | 669b94d0bfe8 | 633c9c36e421 |
| `xlsx.range.unmerge` | `xlsx_range_unmerge` | mutation | ask | part-preserving | false | null | `xlsx.range.unmerge/input@1` | 2c513b776951 | da7848db7066 |
| `xlsx.rows.delete` | `xlsx_rows_delete` | delete | deny | part-preserving | false | null | `xlsx.rows.delete/input@1` | 2b66809c38af | fa5c70d75154 |
| `xlsx.rows.insert` | `xlsx_rows_insert` | mutation | ask | part-preserving | false | null | `xlsx.rows.insert/input@1` | 727452451d1a | fa5c70d75154 |
| `xlsx.sheet.add` | `xlsx_sheet_add` | mutation | ask | part-preserving | false | null | `xlsx.sheet.add/input@1` | fb72d4179f9e | c2ab4399e82f |
| `xlsx.sheet.list` | `xlsx_sheet_list` | read | allow | part-preserving | false | null | `xlsx.sheet.list/input@1` | ce7641bfec47 | 8c1492891a21 |
| `xlsx.sheet.read` | `xlsx_sheet_read` | read | allow | part-preserving | false | null | `xlsx.sheet.read/input@1` | 686498781d3f | c344a32572c0 |
| `xlsx.sheet.remove` | `xlsx_sheet_remove` | delete | deny | part-preserving | false | null | `xlsx.sheet.remove/input@1` | 539285ba2df9 | bc7b296f6065 |
| `xlsx.sheet.rename` | `xlsx_sheet_rename` | mutation | ask | part-preserving | false | null | `xlsx.sheet.rename/input@1` | 56433096eae2 | 8d463326bfd8 |
| `xlsx.styles.compact` | `xlsx_styles_compact` | mutation | ask | part-preserving | false | null | `xlsx.styles.compact/input@1` | 8451c5a3c32f | 4119e192a5c7 |
| `xlsx.transaction.abort` | `xlsx_transaction_abort` | mutation | ask | part-preserving | false | null | `xlsx.transaction.abort/input@1` | ade5571c2bc3 | 4f7f0f1b9542 |
| `xlsx.transaction.apply` | `xlsx_transaction_apply` | mutation | ask | part-preserving | false | null | `xlsx.transaction.apply/input@1` | 80a8dccb671a | 254816ce742d |
| `xlsx.transaction.begin` | `xlsx_transaction_begin` | mutation | ask | part-preserving | false | null | `xlsx.transaction.begin/input@1` | f884b1a783ca | 898b7a075291 |
| `xlsx.transaction.commit` | `xlsx_transaction_commit` | mutation | ask | part-preserving | false | null | `xlsx.transaction.commit/input@1` | 77a2d02bd172 | 4f7f0f1b9542 |
| `xlsx.transaction.status` | `xlsx_transaction_status` | read | allow | part-preserving | false | null | `xlsx.transaction.status/input@1` | 1becb45ed125 | a13a06295140 |

## 조회 / 생성 / 편집 / 검증 / 저장 / 미지원 매핑

- **조회(read, allow)**: `inspect`·`inventory`·`list`·`read`·`find`·`check`·`refresh`·`state`·`status` 동사 함수 + `office_document_open`·`office_document_list`.
- **검증(validate, allow)**: `office_document_validate`(+ 각 inspect/`ref.check`).
- **생성(create, ask)**: `pptx.presentation.create`·`docx.document.create`(새 문서 바이트 반환) · `office_document_create`(workspace 파일 생성 + 세션 바인딩).
- **편집(mutation, ask)**: 위를 제외한 모든 상태 변경 함수 + `office_document_save`.
- **저장**: `office_document_save`(expectedRevision 필수, 디스크 원본 digest 일치 시에만 원자적 temp+rename 저장, no-op 바이트 보존).
- **삭제(delete, deny)**: `delete`·`deleteRow`·`deleteColumn`·`remove`·`clear` 동사 11함수. 기본 `deny`이며 host가 명시적으로 권한을 재정의할 때만 승인 경로로 실행된다.
  `*.batch.execute`·`*.transaction.apply`의 하위 `functionId`도 같은 정책으로 검사해 상위 도구로 삭제 `deny`를 우회할 수 없다.
- **미지원**: 118함수 모두 엔진에 구현되어 있다(미구현·가짜 도구 0). 엔진 수준 미지원 기능 목록은 [`docs/release/CAPABILITY_MATRIX.md`](../../../release/CAPABILITY_MATRIX.md)를 그대로 따르며,
  실행 결과의 `value`·`meta.unsupported`와 `office_document_validate.unsupported`로 보고된다.
  외부 전송(`external-send`)·미등록 capability(`unregistered`)는 엔진 함수가 없고 정책상 항상 `deny`다.

