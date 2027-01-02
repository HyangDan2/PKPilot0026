/**
 * DOCX 함수 카탈로그 — 계약 레지스트리 항목과 입력 스키마.
 *
 * WO-0002A에서 문단·런·섹션(A202), 표·그림 제어(A203)를 계약 함수로 올렸다.
 * 모든 쓰기 함수는 `byte-preserving` 등급이다(대상 파트 밖은 바이트 동일).
 */

import type { FunctionRegistryEntry, JsonSchema } from '@pkpilot0026/contracts';

export const DOCX_TEXT_SET_SCHEMA_ID = 'docx.text.set/input@1';
export const DOCX_TEXT_SET_OUTPUT_SCHEMA_ID = 'docx.text.set/output@1';
export const DOCX_PARAGRAPH_LIST_SCHEMA_ID = 'docx.paragraph.list/input@1';
export const DOCX_PARAGRAPH_INSERT_SCHEMA_ID = 'docx.paragraph.insert/input@1';
export const DOCX_PARAGRAPH_DELETE_SCHEMA_ID = 'docx.paragraph.delete/input@1';
export const DOCX_PARAGRAPH_SET_TEXT_SCHEMA_ID = 'docx.paragraph.setText/input@1';
export const DOCX_SECTION_INSPECT_SCHEMA_ID = 'docx.section.inspect/input@1';
export const DOCX_SECTION_SET_PAGE_SCHEMA_ID = 'docx.section.setPage/input@1';
export const DOCX_TABLE_SET_CELL_TEXT_SCHEMA_ID = 'docx.table.setCellText/input@1';
export const DOCX_TABLE_INSERT_ROW_SCHEMA_ID = 'docx.table.insertRow/input@1';
export const DOCX_TABLE_DELETE_ROW_SCHEMA_ID = 'docx.table.deleteRow/input@1';
export const DOCX_HEADER_FOOTER_INSPECT_SCHEMA_ID = 'docx.headerFooter.inspect/input@1';
export const DOCX_HEADER_FOOTER_SET_TEXT_SCHEMA_ID = 'docx.headerFooter.setText/input@1';
export const DOCX_IMAGE_INSPECT_SCHEMA_ID = 'docx.image.inspect/input@1';
export const DOCX_IMAGE_REPLACE_SCHEMA_ID = 'docx.image.replace/input@1';
export const DOCX_IMAGE_INSERT_SCHEMA_ID = 'docx.image.insert/input@1';
export const DOCX_HEADER_FOOTER_CREATE_SCHEMA_ID = 'docx.headerFooter.create/input@1';
export const DOCX_HEADER_FOOTER_REMOVE_SCHEMA_ID = 'docx.headerFooter.remove/input@1';
export const DOCX_SECTION_COLUMNS_SCHEMA_ID = 'docx.section.setColumns/input@1';
export const DOCX_SECTION_PAGE_NUMBERING_SCHEMA_ID = 'docx.section.setPageNumbering/input@1';
export const DOCX_TEMPLATE_INSPECT_SCHEMA_ID = 'docx.template.inspect/input@1';
export const DOCX_TEMPLATE_FILL_SCHEMA_ID = 'docx.template.fill/input@1';
export const DOCX_CROSS_RUN_REPLACE_SCHEMA_ID = 'docx.text.replaceCrossRun/input@1';
export const DOCX_BATCH_EXECUTE_SCHEMA_ID = 'docx.batch.execute/input@1';
export const DOCX_TRANSACTION_APPLY_SCHEMA_ID = 'docx.transaction.apply/input@1';
export const DOCX_TRANSACTION_ID_SCHEMA_ID = 'docx.transaction.commit/input@1';
export const DOCX_TRANSACTION_STATUS_SCHEMA_ID = 'docx.transaction.status/input@1';
export const DOCX_EMPTY_SCHEMA_ID = 'docx.history.state/input@1';
export const DOCX_REF_CHECK_SCHEMA_ID = 'docx.ref.check/input@1';
export const DOCX_CAPABILITY_INVENTORY_SCHEMA_ID = 'docx.capability.inventory/input@1';

export const DOCX_PARAGRAPH_SCHEMA_ID = 'docx.paragraph.set/input@1';
export const DOCX_CREATE_SCHEMA_ID = 'docx.document.create/input@1';

/* ── R1.1 Contract v1.1.0: 6함수 /input@2 (ref형 추가, @1은 바이트 불변 보존) ── */

export const DOCX_TEXT_SET_V2_SCHEMA_ID = 'docx.text.set/input@2';
export const DOCX_PARAGRAPH_SET_TEXT_V2_SCHEMA_ID = 'docx.paragraph.setText/input@2';
export const DOCX_PARAGRAPH_DELETE_V2_SCHEMA_ID = 'docx.paragraph.delete/input@2';
export const DOCX_TABLE_SET_CELL_TEXT_V2_SCHEMA_ID = 'docx.table.setCellText/input@2';
export const DOCX_TABLE_INSERT_ROW_V2_SCHEMA_ID = 'docx.table.insertRow/input@2';
export const DOCX_TABLE_DELETE_ROW_V2_SCHEMA_ID = 'docx.table.deleteRow/input@2';

export const DOCX_TEXT_EDIT_SCHEMA_ID = 'docx.text.edit/input@1';
export const DOCX_PARAGRAPH_SPLIT_SCHEMA_ID = 'docx.paragraph.split/input@1';
export const DOCX_PARAGRAPH_MERGE_SCHEMA_ID = 'docx.paragraph.merge/input@1';
export const DOCX_RENDER_INSPECT_SCHEMA_ID = 'docx.render.inspect/input@1';
export const DOCX_RENDER_INSPECT_OUTPUT_SCHEMA_ID = 'docx.render.inspect/output@1';

/* ── R1.3 Contract v1.3.0 신규 4함수 ─────────────────────────────── */

export const DOCX_PARAGRAPH_FORMAT_SCHEMA_ID = 'docx.paragraph.format/input@1';
export const DOCX_PAGE_BREAK_INSERT_SCHEMA_ID = 'docx.pageBreak.insert/input@1';
export const DOCX_TABLE_INSERT_COLUMN_SCHEMA_ID = 'docx.table.insertColumn/input@1';
export const DOCX_TABLE_DELETE_COLUMN_SCHEMA_ID = 'docx.table.deleteColumn/input@1';

const RUN_FIELDS: Record<string, JsonSchema> = {
  partName: { type: 'string', description: '기본값은 본문 파트' },
  runIndex: { type: 'integer', minimum: 0 },
  text: { type: 'string', maxLength: 32767 },
  expectedText: { type: 'string', description: '낙관적 잠금. 다르면 STALE_REVISION' },
};

/** 문단·표 셀 런 텍스트 설정. `kind`가 로케이터 키 집합을 결정한다. */
export const DOCX_SET_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxSetTextRequest',
  additionalProperties: false,
  required: ['kind', 'runIndex', 'text'],
  properties: {
    kind: { type: 'string', enum: ['paragraph', 'tableCell'] },
    ...RUN_FIELDS,
    paragraphIndex: { type: 'integer', minimum: 0 },
    table: { type: 'integer', minimum: 0 },
    row: { type: 'integer', minimum: 0 },
    col: { type: 'integer', minimum: 0 },
  },
};

export const DOCX_TEXT_SET_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxSetTextValue',
  required: ['partName', 'before', 'after'],
  properties: {
    partName: { type: 'string' },
    before: { type: 'string' },
    after: { type: 'string' },
  },
};

export const DOCX_PARAGRAPH_LIST_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphListRequest',
  additionalProperties: false,
  properties: {
    partName: { type: 'string', description: '기본값은 본문 파트' },
    limit: { type: 'integer', minimum: 1, maximum: 10000 },
  },
};

export const DOCX_PARAGRAPH_INSERT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphInsertRequest',
  additionalProperties: false,
  required: ['text'],
  properties: {
    text: { type: 'string', maxLength: 32767 },
    index: { type: 'integer', minimum: 0, description: '이 문단 앞에 넣는다. 없으면 끝에' },
    style: { type: 'string', pattern: '^[A-Za-z_][\\w.-]{0,63}$', description: 'w:pStyle id' },
  },
};

export const DOCX_PARAGRAPH_DELETE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphDeleteRequest',
  additionalProperties: false,
  required: ['index'],
  properties: { index: { type: 'integer', minimum: 0 } },
};

export const DOCX_PARAGRAPH_SET_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphSetTextRequest',
  additionalProperties: false,
  required: ['index', 'text'],
  properties: {
    index: { type: 'integer', minimum: 0 },
    text: { type: 'string', maxLength: 32767 },
  },
};

export const DOCX_SECTION_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxSectionInspectRequest',
  additionalProperties: false,
  properties: { partName: { type: 'string' } },
};

const MARGINS: JsonSchema = {
  type: 'object',
  title: 'DocxMargins',
  additionalProperties: false,
  properties: {
    top: { type: 'integer', minimum: 0 },
    right: { type: 'integer', minimum: 0 },
    bottom: { type: 'integer', minimum: 0 },
    left: { type: 'integer', minimum: 0 },
    header: { type: 'integer', minimum: 0 },
    footer: { type: 'integer', minimum: 0 },
    gutter: { type: 'integer', minimum: 0 },
  },
};

export const DOCX_SECTION_SET_PAGE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxSectionSetPageRequest',
  additionalProperties: false,
  properties: {
    sectionIndex: { type: 'integer', minimum: 1, description: '기본값 1' },
    width: { type: 'integer', minimum: 1, description: 'twips (1/20 pt)' },
    height: { type: 'integer', minimum: 1 },
    orientation: { type: 'string', enum: ['portrait', 'landscape'] },
    margins: MARGINS,
  },
};

export const DOCX_TABLE_SET_CELL_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTableSetCellTextRequest',
  additionalProperties: false,
  required: ['table', 'row', 'col', 'text'],
  properties: {
    partName: { type: 'string' },
    table: { type: 'integer', minimum: 0 },
    row: { type: 'integer', minimum: 0 },
    col: { type: 'integer', minimum: 0 },
    text: { type: 'string', maxLength: 32767 },
  },
};

export const DOCX_TABLE_INSERT_ROW_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTableInsertRowRequest',
  additionalProperties: false,
  required: ['table'],
  properties: {
    partName: { type: 'string' },
    table: { type: 'integer', minimum: 0 },
    at: { type: 'integer', minimum: 0 },
    templateRow: { type: 'integer', minimum: 0 },
  },
};

export const DOCX_TABLE_DELETE_ROW_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTableDeleteRowRequest',
  additionalProperties: false,
  required: ['table', 'row'],
  properties: {
    partName: { type: 'string' },
    table: { type: 'integer', minimum: 0 },
    row: { type: 'integer', minimum: 0 },
  },
};

/* ── /input@2 — 주소형(@1과 동일) 또는 ref형 oneOf ─────────────────── */

const REF_FIELD: JsonSchema = {
  type: 'string',
  minLength: 8,
  maxLength: 4096,
  description: 'Stable Object Reference — docx.ref.check/input@1과 같은 제약',
};

export const DOCX_TEXT_SET_V2_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxSetTextRequestV2',
  oneOf: [
    DOCX_SET_TEXT_INPUT_SCHEMA,
    {
      type: 'object',
      title: 'DocxSetTextByRef',
      additionalProperties: false,
      required: ['ref', 'text'],
      properties: {
        ref: REF_FIELD,
        text: { type: 'string', maxLength: 32767 },
        expectedText: { type: 'string', description: '낙관적 잠금. 다르면 STALE_REVISION' },
      },
    },
  ],
};

export const DOCX_PARAGRAPH_SET_TEXT_V2_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphSetTextRequestV2',
  oneOf: [
    DOCX_PARAGRAPH_SET_TEXT_INPUT_SCHEMA,
    {
      type: 'object',
      title: 'DocxParagraphSetTextByRef',
      additionalProperties: false,
      required: ['ref', 'text'],
      properties: {
        ref: REF_FIELD,
        text: { type: 'string', maxLength: 32767 },
      },
    },
  ],
};

export const DOCX_PARAGRAPH_DELETE_V2_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphDeleteRequestV2',
  oneOf: [
    DOCX_PARAGRAPH_DELETE_INPUT_SCHEMA,
    {
      type: 'object',
      title: 'DocxParagraphDeleteByRef',
      additionalProperties: false,
      required: ['ref'],
      properties: { ref: REF_FIELD },
    },
  ],
};

export const DOCX_TABLE_SET_CELL_TEXT_V2_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTableSetCellTextRequestV2',
  oneOf: [
    DOCX_TABLE_SET_CELL_TEXT_INPUT_SCHEMA,
    {
      type: 'object',
      title: 'DocxTableSetCellTextByRef',
      additionalProperties: false,
      required: ['ref', 'row', 'col', 'text'],
      properties: {
        ref: REF_FIELD,
        row: { type: 'integer', minimum: 0 },
        col: { type: 'integer', minimum: 0 },
        text: { type: 'string', maxLength: 32767 },
      },
    },
  ],
};

export const DOCX_TABLE_INSERT_ROW_V2_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTableInsertRowRequestV2',
  oneOf: [
    DOCX_TABLE_INSERT_ROW_INPUT_SCHEMA,
    {
      type: 'object',
      title: 'DocxTableInsertRowByRef',
      additionalProperties: false,
      required: ['ref'],
      properties: {
        ref: REF_FIELD,
        at: { type: 'integer', minimum: 0 },
        templateRow: { type: 'integer', minimum: 0 },
      },
    },
  ],
};

export const DOCX_TABLE_DELETE_ROW_V2_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTableDeleteRowRequestV2',
  oneOf: [
    DOCX_TABLE_DELETE_ROW_INPUT_SCHEMA,
    {
      type: 'object',
      title: 'DocxTableDeleteRowByRef',
      additionalProperties: false,
      required: ['ref', 'row'],
      properties: {
        ref: REF_FIELD,
        row: { type: 'integer', minimum: 0 },
      },
    },
  ],
};

/* ── R1.1 Contract v1.1.0 신규 3함수 ─────────────────────────────────── */

export const DOCX_IMAGE_INSERT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxImageInsertRequest',
  additionalProperties: false,
  required: ['dataBase64'],
  properties: {
    dataBase64: { type: 'string', minLength: 1, maxLength: 48_000_000 },
    mimeType: { type: 'string', enum: ['image/png', 'image/jpeg'] },
    widthEmu: { type: 'integer', minimum: 9525, maximum: 20_000_000 },
    heightEmu: { type: 'integer', minimum: 9525, maximum: 20_000_000 },
    name: { type: 'string', minLength: 1, maxLength: 128 },
    description: { type: 'string', maxLength: 1024 },
    index: { type: 'integer', minimum: 0 },
  },
};

export const DOCX_TEXT_EDIT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTextEditRequest',
  additionalProperties: false,
  required: ['start', 'end', 'text'],
  properties: {
    kind: { type: 'string', enum: ['paragraph', 'tableCell'] },
    ref: REF_FIELD,
    partName: { type: 'string' },
    paragraphIndex: { type: 'integer', minimum: 0 },
    table: { type: 'integer', minimum: 0 },
    row: { type: 'integer', minimum: 0 },
    col: { type: 'integer', minimum: 0 },
    cellParagraphIndex: { type: 'integer', minimum: 0, description: '셀 안 문단 순번(기본 0)' },
    start: { type: 'integer', minimum: 0 },
    end: { type: 'integer', minimum: 0 },
    text: { type: 'string', maxLength: 32767 },
    expectedText: { type: 'string', description: '낙관적 잠금 — 현재 문단 평문과 다르면 STALE_REVISION' },
  },
};

export const DOCX_PARAGRAPH_SPLIT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphSplitRequest',
  additionalProperties: false,
  required: ['offset'],
  properties: {
    index: { type: 'integer', minimum: 0 },
    ref: REF_FIELD,
    offset: { type: 'integer', minimum: 0 },
    expectedText: { type: 'string' },
  },
};

export const DOCX_PARAGRAPH_MERGE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphMergeRequest',
  additionalProperties: false,
  properties: {
    index: { type: 'integer', minimum: 0 },
    ref: REF_FIELD,
  },
};

export const DOCX_TEXT_EDIT_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTextEditValue',
  required: ['partName', 'before', 'after', 'target'],
  properties: {
    partName: { type: 'string' },
    before: { type: 'string' },
    after: { type: 'string' },
    target: {
      oneOf: [
        {
          type: 'object',
          title: 'DocxParagraphAddress',
          required: ['kind', 'partName', 'paragraphIndex', 'runIndex'],
          properties: {
            kind: { type: 'string', enum: ['paragraph'] },
            partName: { type: 'string' },
            paragraphIndex: { type: 'integer', minimum: 0 },
            runIndex: { type: 'integer', minimum: 0 },
          },
        },
        {
          type: 'object',
          title: 'DocxTableCellAddress',
          required: ['kind', 'partName', 'table', 'row', 'col', 'runIndex'],
          properties: {
            kind: { type: 'string', enum: ['tableCell'] },
            partName: { type: 'string' },
            table: { type: 'integer', minimum: 0 },
            row: { type: 'integer', minimum: 0 },
            col: { type: 'integer', minimum: 0 },
            runIndex: { type: 'integer', minimum: 0 },
          },
        },
      ],
    },
  },
};

export const DOCX_PARAGRAPH_SPLIT_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphSplitValue',
  required: ['partName', 'index', 'before', 'left', 'right', 'insertedIndex'],
  properties: {
    partName: { type: 'string' },
    index: { type: 'integer', minimum: 0 },
    before: { type: 'string' },
    left: { type: 'string' },
    right: { type: 'string' },
    insertedIndex: { type: 'integer', minimum: 0 },
  },
};

export const DOCX_PARAGRAPH_MERGE_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphMergeValue',
  required: ['partName', 'index', 'beforeLeft', 'beforeRight', 'after'],
  properties: {
    partName: { type: 'string' },
    index: { type: 'integer', minimum: 0 },
    beforeLeft: { type: 'string' },
    beforeRight: { type: 'string' },
    after: { type: 'string' },
  },
};

export const DOCX_HEADER_FOOTER_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxHeaderFooterInspectRequest',
  additionalProperties: false,
  properties: {},
};

export const DOCX_HEADER_FOOTER_SET_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxHeaderFooterSetTextRequest',
  additionalProperties: false,
  required: ['role', 'paragraphIndex', 'runIndex', 'text'],
  properties: {
    role: { type: 'string', enum: ['header', 'footer'] },
    type: { type: 'string', enum: ['default', 'first', 'even'], description: '기본값 default' },
    section: { type: 'integer', minimum: 1, description: '기본값 1' },
    paragraphIndex: { type: 'integer', minimum: 0 },
    runIndex: { type: 'integer', minimum: 0 },
    text: { type: 'string', maxLength: 32767 },
    expectedText: { type: 'string' },
  },
};

export const DOCX_IMAGE_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxImageInspectRequest',
  additionalProperties: false,
  properties: {},
};

export const DOCX_IMAGE_REPLACE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxImageReplaceRequest',
  additionalProperties: false,
  required: ['partName', 'dataBase64'],
  properties: {
    partName: { type: 'string', description: 'word/media/… 파트 이름' },
    dataBase64: { type: 'string', minLength: 1, maxLength: 48_000_000 },
  },
};

const SECTION_INDEX = { type: 'integer', minimum: 1 } as const;
const HF_TYPE = { type: 'string', enum: ['default', 'first', 'even'] } as const;
const WHITESPACE = { type: 'string', maxLength: 8 } as const;

/** A303 — 머리글/바닥글 파트 생성. */
export const DOCX_HEADER_FOOTER_CREATE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxHeaderFooterCreateRequest',
  additionalProperties: false,
  required: ['role'],
  properties: {
    role: { type: 'string', enum: ['header', 'footer'] },
    type: HF_TYPE,
    section: SECTION_INDEX,
    text: { type: 'string', maxLength: 32767 },
    paragraphs: { type: 'array', maxItems: 100, items: { type: 'string', maxLength: 32767 } },
  },
};

export const DOCX_HEADER_FOOTER_REMOVE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxHeaderFooterRemoveRequest',
  additionalProperties: false,
  required: ['role'],
  properties: {
    role: { type: 'string', enum: ['header', 'footer'] },
    type: HF_TYPE,
    section: SECTION_INDEX,
    deletePart: { type: 'boolean', description: '참조가 모두 사라진 파트를 삭제한다(기본 false = 보존)' },
  },
};

/** A303 — 다단 설정. */
export const DOCX_SECTION_COLUMNS_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxSectionColumnsRequest',
  additionalProperties: false,
  properties: {
    sectionIndex: SECTION_INDEX,
    count: { type: 'integer', minimum: 1, maximum: 45 },
    space: { type: 'integer', minimum: 0, maximum: 31680 },
    separator: { type: 'boolean' },
    widths: { type: 'array', maxItems: 45, items: { type: 'integer', minimum: 1 } },
  },
};

/** A303 — 페이지 번호 형식·시작. */
export const DOCX_SECTION_PAGE_NUMBERING_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxSectionPageNumberingRequest',
  additionalProperties: false,
  properties: {
    sectionIndex: SECTION_INDEX,
    start: { type: 'integer', minimum: 0, maximum: 2147483647 },
    format: { type: 'string', maxLength: 32 },
  },
};

/** A304 — 템플릿 토큰 조회. */
export const DOCX_TEMPLATE_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTemplateInspectRequest',
  additionalProperties: false,
  properties: {
    partName: { type: 'string' },
    open: WHITESPACE,
    close: WHITESPACE,
  },
};

/** A304 — 템플릿 토큰 치환. */
export const DOCX_TEMPLATE_FILL_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTemplateFillRequest',
  additionalProperties: false,
  required: ['values'],
  properties: {
    values: { type: 'object' },
    partName: { type: 'string' },
    open: WHITESPACE,
    close: WHITESPACE,
    missing: { type: 'string', enum: ['keep', 'empty', 'fail'] },
  },
};

/** A304 — 문단 안 여러 런에 걸친 치환. */
export const DOCX_CROSS_RUN_REPLACE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxCrossRunReplaceRequest',
  additionalProperties: false,
  required: ['find', 'replace'],
  properties: {
    find: { type: 'string', minLength: 1, maxLength: 32767 },
    replace: { type: 'string', maxLength: 32767 },
    partName: { type: 'string' },
    caseSensitive: { type: 'boolean' },
    maxReplacements: { type: 'integer', minimum: 1, maximum: 100000 },
  },
};

const BATCH_OPERATION_SCHEMA: JsonSchema = {
  type: 'object',
  additionalProperties: false,
  required: ['operationId', 'functionId', 'request'],
  properties: {
    operationId: { type: 'string', minLength: 1, maxLength: 128 },
    functionId: { type: 'string', minLength: 3, maxLength: 128 },
    request: { type: 'object' },
    expectedRevision: { type: 'string' },
  },
};

export const BATCH_EXECUTE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxBatchExecuteRequest',
  additionalProperties: false,
  required: ['operations'],
  properties: {
    batchId: { type: 'string', minLength: 1, maxLength: 128 },
    operations: { type: 'array', minItems: 1, maxItems: 1000, items: BATCH_OPERATION_SCHEMA },
    atomicity: { type: 'string', enum: ['all-or-nothing', 'best-effort'] },
    conflictScope: { type: 'string', enum: ['object', 'part'] },
  },
};

export const TRANSACTION_APPLY_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTransactionApplyRequest',
  additionalProperties: false,
  required: ['transactionId', 'functionId', 'request'],
  properties: {
    transactionId: { type: 'string', minLength: 1, maxLength: 128 },
    operationId: { type: 'string', minLength: 1, maxLength: 128 },
    functionId: { type: 'string', minLength: 3, maxLength: 128 },
    request: { type: 'object' },
    expectedRevision: { type: 'string' },
  },
};

export const TRANSACTION_ID_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTransactionIdRequest',
  additionalProperties: false,
  required: ['transactionId'],
  properties: { transactionId: { type: 'string', minLength: 1, maxLength: 128 } },
};

export const TRANSACTION_STATUS_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTransactionStatusRequest',
  additionalProperties: false,
  properties: { transactionId: { type: 'string', minLength: 1, maxLength: 128 } },
};

export const EMPTY_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxEmptyRequest',
  additionalProperties: false,
  properties: {},
};

export const REF_CHECK_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxRefCheckRequest',
  additionalProperties: false,
  required: ['ref'],
  properties: { ref: { type: 'string', minLength: 8, maxLength: 4096 } },
};

export const CAPABILITY_INVENTORY_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxCapabilityInventoryRequest',
  additionalProperties: false,
  properties: {},
};

/** R1.2 Contract v1.2.0 — `docx.render.inspect` 입력(읽기 전용). */
export const RENDER_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxRenderInspectRequest',
  additionalProperties: false,
  properties: {
    partName: { type: 'string', maxLength: 256, description: '생략 시 본문 파트(officeDocument)' },
    paragraphIndex: { type: 'integer', minimum: 0, description: '본문 직계 문단 1개 상세 조회' },
    tableIndex: { type: 'integer', minimum: 0, description: '본문 직계 표 1개 상세 조회(paragraphIndex와 동시 금지)' },
    include: {
      type: 'array',
      uniqueItems: true,
      items: {
        type: 'string',
        enum: ['paragraphs', 'tables', 'styles', 'numbering', 'theme', 'sections', 'images', 'headersFooters'],
      },
    },
    limit: { type: 'integer', minimum: 1, maximum: 10000 },
  },
};

const HEX_COLOR_OR_NULL: JsonSchema = {
  oneOf: [
    { type: 'string', pattern: '^#?[0-9A-Fa-f]{6}$' },
    { type: 'null' },
  ],
};

const STYLE_ID_OR_NULL: JsonSchema = {
  oneOf: [
    { type: 'string', pattern: '^[A-Za-z_][\\w.-]{0,63}$' },
    { type: 'null' },
  ],
};

/** R1.3 — 문단 서식(정렬·스타일·런 글꼴). index 또는 ref 중 하나로 대상 문단을 지목한다. */
export const DOCX_PARAGRAPH_FORMAT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxParagraphFormatRequest',
  additionalProperties: false,
  properties: {
    partName: { type: 'string' },
    index: { type: 'integer', minimum: 0 },
    ref: REF_FIELD,
    align: { type: 'string', enum: ['left', 'center', 'right', 'both'] },
    styleId: STYLE_ID_OR_NULL,
    fontFamily: { type: 'string', minLength: 1, maxLength: 128 },
    fontSizePt: { type: 'number', minimum: 1, maximum: 400 },
    bold: { type: 'boolean' },
    italic: { type: 'boolean' },
    underline: { type: 'boolean' },
    color: HEX_COLOR_OR_NULL,
  },
};

/** R1.3 — 페이지 나누기 문단 삽입. index가 없으면 본문 끝. */
export const DOCX_PAGE_BREAK_INSERT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxPageBreakInsertRequest',
  additionalProperties: false,
  properties: {
    index: { type: 'integer', minimum: 0, description: '이 문단 앞에 페이지 나누기를 넣는다. 없으면 본문 끝' },
  },
};

/** R1.3 — 표 열 삽입(주소형 또는 ref형). */
export const DOCX_TABLE_INSERT_COLUMN_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTableInsertColumnRequestV1',
  oneOf: [
    {
      type: 'object',
      title: 'DocxTableInsertColumnAddress',
      additionalProperties: false,
      required: ['table'],
      properties: {
        partName: { type: 'string' },
        table: { type: 'integer', minimum: 0 },
        at: { type: 'integer', minimum: 0, description: '이 열 뒤에 넣는다. 없으면 마지막 열 뒤' },
        templateCol: { type: 'integer', minimum: 0 },
      },
    },
    {
      type: 'object',
      title: 'DocxTableInsertColumnByRef',
      additionalProperties: false,
      required: ['ref'],
      properties: {
        ref: REF_FIELD,
        at: { type: 'integer', minimum: 0 },
        templateCol: { type: 'integer', minimum: 0 },
      },
    },
  ],
};

/** R1.3 — 표 열 삭제(주소형 또는 ref형). */
export const DOCX_TABLE_DELETE_COLUMN_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxTableDeleteColumnRequestV1',
  oneOf: [
    {
      type: 'object',
      title: 'DocxTableDeleteColumnAddress',
      additionalProperties: false,
      required: ['table', 'col'],
      properties: {
        partName: { type: 'string' },
        table: { type: 'integer', minimum: 0 },
        col: { type: 'integer', minimum: 0 },
      },
    },
    {
      type: 'object',
      title: 'DocxTableDeleteColumnByRef',
      additionalProperties: false,
      required: ['ref', 'col'],
      properties: {
        ref: REF_FIELD,
        col: { type: 'integer', minimum: 0 },
      },
    },
  ],
};

export const RENDER_INSPECT_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'DocxRenderInspectValue',
  required: ['format', 'partName', 'isBody', 'paragraphs', 'tables', 'images', 'warnings', 'truncated'],
  properties: {
    format: { type: 'string', enum: ['docx'] },
    partName: { type: 'string' },
    isBody: { type: 'boolean' },
    paragraphs: { type: 'array', items: { type: 'object' } },
    tables: { type: 'array', items: { type: 'object' } },
    images: { type: 'array', items: { type: 'object' } },
    warnings: { type: 'array', items: { type: 'object' } },
    truncated: { type: 'boolean' },
  },
};

const ERROR_CODES = [
  'INVALID_PACKAGE',
  'INVALID_REQUEST',
  'PART_NOT_FOUND',
  'TARGET_NOT_FOUND',
  'AMBIGUOUS_TARGET',
  'UNSUPPORTED_VALUE',
  'UNSUPPORTED_FEATURE',
  'STALE_REVISION',
  'LIMIT_EXCEEDED',
  'INTERNAL',
] as const;

const EVIDENCE = ['packages/docx/test/structure.test.ts', 'packages/docx/test/object-control.test.ts'];

const ADVANCED_EVIDENCE = ['packages/docx/test/advanced.test.ts'];

const TRANSACTION_EVIDENCE = ['tests/core/transaction.test.ts', 'tests/core/gate-a3.test.ts'];

function entry(
  functionId: string,
  ko: string,
  en: string,
  inputSchemaId: string,
  outputSchemaId: string,
  evidence: string[],
  options: { creates?: boolean; preservation?: 'byte-preserving' | 'part-preserving' | 'semantic' } = {},
): FunctionRegistryEntry {
  return {
    identity: { functionId, version: '1.0.0', namespace: 'pkpilot.core.docx', displayName: { en, ko } },
    documentFormats: ['docx'],
    inputSchemaId,
    outputSchemaId,
    errorCodes: [...ERROR_CODES],
    preservation: options.preservation ?? 'byte-preserving',
    creates: options.creates ?? false,
    evidence,
  };
}

const output = (schemaId: string): string => schemaId.replace('/input@1', '/output@1');

export const DOCX_FUNCTIONS: FunctionRegistryEntry[] = [
  entry(
    'docx.text.set',
    '런/표 셀 텍스트 설정',
    'Set run or table-cell text',
    DOCX_TEXT_SET_V2_SCHEMA_ID,
    DOCX_TEXT_SET_OUTPUT_SCHEMA_ID,
    ['packages/docx/test/preservation.test.ts'],
  ),
  entry(
    'docx.paragraph.list',
    '문단 조회',
    'List paragraphs',
    DOCX_PARAGRAPH_LIST_SCHEMA_ID,
    output(DOCX_PARAGRAPH_LIST_SCHEMA_ID),
    ['packages/docx/test/structure.test.ts'],
  ),
  entry(
    'docx.paragraph.insert',
    '문단 추가',
    'Insert paragraph',
    DOCX_PARAGRAPH_INSERT_SCHEMA_ID,
    output(DOCX_PARAGRAPH_INSERT_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.paragraph.delete',
    '문단 삭제',
    'Delete paragraph',
    DOCX_PARAGRAPH_DELETE_V2_SCHEMA_ID,
    output(DOCX_PARAGRAPH_DELETE_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.paragraph.setText',
    '문단 텍스트 설정',
    'Set paragraph text',
    DOCX_PARAGRAPH_SET_TEXT_V2_SCHEMA_ID,
    output(DOCX_PARAGRAPH_SET_TEXT_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.section.inspect',
    '섹션 조회',
    'Inspect sections',
    DOCX_SECTION_INSPECT_SCHEMA_ID,
    output(DOCX_SECTION_INSPECT_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.section.setPage',
    '섹션 페이지 설정',
    'Set section page layout',
    DOCX_SECTION_SET_PAGE_SCHEMA_ID,
    output(DOCX_SECTION_SET_PAGE_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.table.setCellText',
    '표 셀 텍스트 설정',
    'Set table cell text',
    DOCX_TABLE_SET_CELL_TEXT_V2_SCHEMA_ID,
    output(DOCX_TABLE_SET_CELL_TEXT_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.table.insertRow',
    '표 행 추가',
    'Insert table row',
    DOCX_TABLE_INSERT_ROW_V2_SCHEMA_ID,
    output(DOCX_TABLE_INSERT_ROW_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.table.deleteRow',
    '표 행 삭제',
    'Delete table row',
    DOCX_TABLE_DELETE_ROW_V2_SCHEMA_ID,
    output(DOCX_TABLE_DELETE_ROW_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.headerFooter.inspect',
    '머리글·바닥글 조회',
    'Inspect headers and footers',
    DOCX_HEADER_FOOTER_INSPECT_SCHEMA_ID,
    output(DOCX_HEADER_FOOTER_INSPECT_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.headerFooter.setText',
    '머리글·바닥글 텍스트 설정',
    'Set header/footer text',
    DOCX_HEADER_FOOTER_SET_TEXT_SCHEMA_ID,
    output(DOCX_HEADER_FOOTER_SET_TEXT_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.image.inspect',
    '그림 조회',
    'Inspect images',
    DOCX_IMAGE_INSPECT_SCHEMA_ID,
    output(DOCX_IMAGE_INSPECT_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.image.replace',
    '그림 데이터 교체',
    'Replace image data',
    DOCX_IMAGE_REPLACE_SCHEMA_ID,
    output(DOCX_IMAGE_REPLACE_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.image.insert',
    '인라인 그림 삽입',
    'Insert inline image',
    DOCX_IMAGE_INSERT_SCHEMA_ID,
    output(DOCX_IMAGE_INSERT_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.headerFooter.create',
    '머리글·바닥글 생성',
    'Create header or footer',
    DOCX_HEADER_FOOTER_CREATE_SCHEMA_ID,
    output(DOCX_HEADER_FOOTER_CREATE_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'docx.headerFooter.remove',
    '머리글·바닥글 참조 제거',
    'Remove header or footer reference',
    DOCX_HEADER_FOOTER_REMOVE_SCHEMA_ID,
    output(DOCX_HEADER_FOOTER_REMOVE_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'docx.section.setColumns',
    '섹션 다단 설정',
    'Set section columns',
    DOCX_SECTION_COLUMNS_SCHEMA_ID,
    output(DOCX_SECTION_COLUMNS_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'docx.section.setPageNumbering',
    '페이지 번호 설정',
    'Set page numbering',
    DOCX_SECTION_PAGE_NUMBERING_SCHEMA_ID,
    output(DOCX_SECTION_PAGE_NUMBERING_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'docx.template.inspect',
    '템플릿 토큰 조회',
    'Inspect template tokens',
    DOCX_TEMPLATE_INSPECT_SCHEMA_ID,
    output(DOCX_TEMPLATE_INSPECT_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'docx.template.fill',
    '템플릿 토큰 치환',
    'Fill template tokens',
    DOCX_TEMPLATE_FILL_SCHEMA_ID,
    output(DOCX_TEMPLATE_FILL_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'docx.text.replaceCrossRun',
    '런 경계 텍스트 치환',
    'Replace text across runs',
    DOCX_CROSS_RUN_REPLACE_SCHEMA_ID,
    output(DOCX_CROSS_RUN_REPLACE_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'docx.batch.execute',
    '배치 실행',
    'Execute a batch',
    DOCX_BATCH_EXECUTE_SCHEMA_ID,
    output(DOCX_BATCH_EXECUTE_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'docx.transaction.begin',
    '트랜잭션 시작',
    'Begin transaction',
    DOCX_EMPTY_SCHEMA_ID,
    output(DOCX_EMPTY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'docx.transaction.apply',
    '트랜잭션 적용',
    'Apply within transaction',
    DOCX_TRANSACTION_APPLY_SCHEMA_ID,
    output(DOCX_TRANSACTION_APPLY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'docx.transaction.commit',
    '트랜잭션 커밋',
    'Commit transaction',
    DOCX_TRANSACTION_ID_SCHEMA_ID,
    output(DOCX_TRANSACTION_ID_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'docx.transaction.abort',
    '트랜잭션 중단',
    'Abort transaction',
    DOCX_TRANSACTION_ID_SCHEMA_ID,
    output(DOCX_TRANSACTION_ID_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'docx.transaction.status',
    '트랜잭션 상태',
    'Transaction status',
    DOCX_TRANSACTION_STATUS_SCHEMA_ID,
    output(DOCX_TRANSACTION_STATUS_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'docx.history.undo',
    '되돌리기',
    'Undo',
    DOCX_EMPTY_SCHEMA_ID,
    output(DOCX_EMPTY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'docx.history.redo',
    '다시하기',
    'Redo',
    DOCX_EMPTY_SCHEMA_ID,
    output(DOCX_EMPTY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'docx.history.state',
    '히스토리 상태',
    'History state',
    DOCX_EMPTY_SCHEMA_ID,
    output(DOCX_EMPTY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'docx.ref.check',
    '참조 수명주기 확인',
    'Check object reference',
    DOCX_REF_CHECK_SCHEMA_ID,
    output(DOCX_REF_CHECK_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'docx.ref.refresh',
    '참조 갱신',
    'Refresh object reference',
    DOCX_REF_CHECK_SCHEMA_ID,
    output(DOCX_REF_CHECK_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'docx.capability.inventory',
    'Capability 인벤토리',
    'Capability inventory',
    DOCX_CAPABILITY_INVENTORY_SCHEMA_ID,
    output(DOCX_CAPABILITY_INVENTORY_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  {
    identity: {
      functionId: 'docx.document.create',
      version: '1.0.0',
      namespace: 'pkpilot.core.docx.create',
      displayName: { en: 'Create document', ko: '문서 생성' },
    },
    documentFormats: ['docx'],
    inputSchemaId: DOCX_CREATE_SCHEMA_ID,
    outputSchemaId: 'docx.document.create/output@1',
    errorCodes: ['INVALID_REQUEST', 'UNSUPPORTED_VALUE', 'INTERNAL'],
    preservation: 'semantic',
    creates: true,
    evidence: ['packages/docx/test/create.test.ts'],
  },
  entry(
    'docx.text.edit',
    '문단 문자 범위 편집',
    'Edit paragraph text range',
    DOCX_TEXT_EDIT_SCHEMA_ID,
    output(DOCX_TEXT_EDIT_SCHEMA_ID),
    ['packages/docx/test/text-edit-preservation.test.ts'],
  ),
  entry(
    'docx.paragraph.split',
    '문단 분할',
    'Split paragraph',
    DOCX_PARAGRAPH_SPLIT_SCHEMA_ID,
    output(DOCX_PARAGRAPH_SPLIT_SCHEMA_ID),
    ['packages/docx/test/text-edit-preservation.test.ts'],
  ),
  entry(
    'docx.paragraph.merge',
    '문단 병합',
    'Merge paragraphs',
    DOCX_PARAGRAPH_MERGE_SCHEMA_ID,
    output(DOCX_PARAGRAPH_MERGE_SCHEMA_ID),
    ['packages/docx/test/text-edit-preservation.test.ts'],
  ),
  entry(
    'docx.render.inspect',
    '문서 렌더 속성 조회',
    'Inspect document render properties',
    DOCX_RENDER_INSPECT_SCHEMA_ID,
    DOCX_RENDER_INSPECT_OUTPUT_SCHEMA_ID,
    ['packages/docx/test/render-inspect.test.ts'],
  ),
  entry(
    'docx.paragraph.format',
    '문단 서식 설정',
    'Format paragraph',
    DOCX_PARAGRAPH_FORMAT_SCHEMA_ID,
    DOCX_PARAGRAPH_FORMAT_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/docx/test/r13-format-table.test.ts'],
  ),
  entry(
    'docx.pageBreak.insert',
    '페이지 나누기 삽입',
    'Insert page break',
    DOCX_PAGE_BREAK_INSERT_SCHEMA_ID,
    DOCX_PAGE_BREAK_INSERT_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/docx/test/r13-format-table.test.ts'],
  ),
  entry(
    'docx.table.insertColumn',
    '표 열 삽입',
    'Insert table column',
    DOCX_TABLE_INSERT_COLUMN_SCHEMA_ID,
    DOCX_TABLE_INSERT_COLUMN_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/docx/test/r13-format-table.test.ts'],
  ),
  entry(
    'docx.table.deleteColumn',
    '표 열 삭제',
    'Delete table column',
    DOCX_TABLE_DELETE_COLUMN_SCHEMA_ID,
    DOCX_TABLE_DELETE_COLUMN_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/docx/test/r13-format-table.test.ts'],
  ),
];


/**
 * 생성 요청 스키마 (A504) — 생성 경로도 계약 함수이므로 입력 스키마를 갖는다.
 * `createDocx()`가 이 스키마로 검증한 뒤에만 라이브러리를 부른다.
 */
export const DOCX_CREATE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'CreateDocxRequest',
  additionalProperties: false,
  properties: {
    title: { type: 'string', maxLength: 200 },
    author: { type: 'string', maxLength: 200 },
    createdAt: { type: 'string', maxLength: 40 },
    paragraphs: {
      type: 'array',
      maxItems: 5000,
      items: {
        type: 'object',
        title: 'CreateParagraphSpec',
        required: ['text'],
        additionalProperties: false,
        properties: {
          text: { type: 'string', maxLength: 32767 },
          heading: { type: 'boolean' },
          bold: { type: 'boolean' },
        },
      },
    },
  },
};

/**
 * 입력 스키마 레지스트리 — 카탈로그의 `inputSchemaId`를 실제 스키마 객체로 푼다.
 * 엔진이 검증에 쓰는 그 객체를 담는다(A504 manifest의 단일 소스).
 */
export const DOCX_INPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = {
  'docx.text.set/input@1': DOCX_SET_TEXT_INPUT_SCHEMA,
  'docx.paragraph.list/input@1': DOCX_PARAGRAPH_LIST_INPUT_SCHEMA,
  'docx.paragraph.insert/input@1': DOCX_PARAGRAPH_INSERT_INPUT_SCHEMA,
  'docx.paragraph.delete/input@1': DOCX_PARAGRAPH_DELETE_INPUT_SCHEMA,
  'docx.paragraph.setText/input@1': DOCX_PARAGRAPH_SET_TEXT_INPUT_SCHEMA,
  'docx.section.inspect/input@1': DOCX_SECTION_INSPECT_INPUT_SCHEMA,
  'docx.section.setPage/input@1': DOCX_SECTION_SET_PAGE_INPUT_SCHEMA,
  'docx.table.setCellText/input@1': DOCX_TABLE_SET_CELL_TEXT_INPUT_SCHEMA,
  'docx.table.insertRow/input@1': DOCX_TABLE_INSERT_ROW_INPUT_SCHEMA,
  'docx.table.deleteRow/input@1': DOCX_TABLE_DELETE_ROW_INPUT_SCHEMA,
  'docx.headerFooter.inspect/input@1': DOCX_HEADER_FOOTER_INSPECT_INPUT_SCHEMA,
  'docx.headerFooter.setText/input@1': DOCX_HEADER_FOOTER_SET_TEXT_INPUT_SCHEMA,
  'docx.image.inspect/input@1': DOCX_IMAGE_INSPECT_INPUT_SCHEMA,
  'docx.image.replace/input@1': DOCX_IMAGE_REPLACE_INPUT_SCHEMA,
  'docx.image.insert/input@1': DOCX_IMAGE_INSERT_INPUT_SCHEMA,
  'docx.headerFooter.create/input@1': DOCX_HEADER_FOOTER_CREATE_INPUT_SCHEMA,
  'docx.headerFooter.remove/input@1': DOCX_HEADER_FOOTER_REMOVE_INPUT_SCHEMA,
  'docx.section.setColumns/input@1': DOCX_SECTION_COLUMNS_INPUT_SCHEMA,
  'docx.section.setPageNumbering/input@1': DOCX_SECTION_PAGE_NUMBERING_INPUT_SCHEMA,
  'docx.template.inspect/input@1': DOCX_TEMPLATE_INSPECT_INPUT_SCHEMA,
  'docx.template.fill/input@1': DOCX_TEMPLATE_FILL_INPUT_SCHEMA,
  'docx.text.replaceCrossRun/input@1': DOCX_CROSS_RUN_REPLACE_INPUT_SCHEMA,
  'docx.batch.execute/input@1': BATCH_EXECUTE_INPUT_SCHEMA,
  'docx.history.state/input@1': EMPTY_INPUT_SCHEMA,
  'docx.transaction.apply/input@1': TRANSACTION_APPLY_INPUT_SCHEMA,
  'docx.transaction.commit/input@1': TRANSACTION_ID_INPUT_SCHEMA,
  'docx.transaction.status/input@1': TRANSACTION_STATUS_INPUT_SCHEMA,
  'docx.ref.check/input@1': REF_CHECK_INPUT_SCHEMA,
  'docx.capability.inventory/input@1': CAPABILITY_INVENTORY_INPUT_SCHEMA,
  'docx.text.set/input@2': DOCX_TEXT_SET_V2_INPUT_SCHEMA,
  'docx.paragraph.setText/input@2': DOCX_PARAGRAPH_SET_TEXT_V2_INPUT_SCHEMA,
  'docx.paragraph.delete/input@2': DOCX_PARAGRAPH_DELETE_V2_INPUT_SCHEMA,
  'docx.table.setCellText/input@2': DOCX_TABLE_SET_CELL_TEXT_V2_INPUT_SCHEMA,
  'docx.table.insertRow/input@2': DOCX_TABLE_INSERT_ROW_V2_INPUT_SCHEMA,
  'docx.table.deleteRow/input@2': DOCX_TABLE_DELETE_ROW_V2_INPUT_SCHEMA,
  'docx.text.edit/input@1': DOCX_TEXT_EDIT_INPUT_SCHEMA,
  'docx.paragraph.split/input@1': DOCX_PARAGRAPH_SPLIT_INPUT_SCHEMA,
  'docx.paragraph.merge/input@1': DOCX_PARAGRAPH_MERGE_INPUT_SCHEMA,
  [DOCX_RENDER_INSPECT_SCHEMA_ID]: RENDER_INSPECT_INPUT_SCHEMA,
  [DOCX_CREATE_SCHEMA_ID]: DOCX_CREATE_INPUT_SCHEMA,
  [DOCX_PARAGRAPH_FORMAT_SCHEMA_ID]: DOCX_PARAGRAPH_FORMAT_INPUT_SCHEMA,
  [DOCX_PAGE_BREAK_INSERT_SCHEMA_ID]: DOCX_PAGE_BREAK_INSERT_INPUT_SCHEMA,
  [DOCX_TABLE_INSERT_COLUMN_SCHEMA_ID]: DOCX_TABLE_INSERT_COLUMN_INPUT_SCHEMA,
  [DOCX_TABLE_DELETE_COLUMN_SCHEMA_ID]: DOCX_TABLE_DELETE_COLUMN_INPUT_SCHEMA,
};

/** 값 스키마가 물질화된 출력 — manifest가 `materialized:true`로 표시한다. */
export const DOCX_OUTPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = {
  [DOCX_TEXT_SET_OUTPUT_SCHEMA_ID]: DOCX_TEXT_SET_OUTPUT_SCHEMA,
  'docx.text.edit/output@1': DOCX_TEXT_EDIT_OUTPUT_SCHEMA,
  'docx.paragraph.split/output@1': DOCX_PARAGRAPH_SPLIT_OUTPUT_SCHEMA,
  'docx.paragraph.merge/output@1': DOCX_PARAGRAPH_MERGE_OUTPUT_SCHEMA,
  [DOCX_RENDER_INSPECT_OUTPUT_SCHEMA_ID]: RENDER_INSPECT_OUTPUT_SCHEMA,
};

export const DOCX_FUNCTION_IDS = DOCX_FUNCTIONS.map((entryValue) => entryValue.identity.functionId);
