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
export const DOCX_PARAGRAPH_SCHEMA_ID = 'docx.paragraph.set/input@1';
export const DOCX_CREATE_SCHEMA_ID = 'docx.document.create/input@1';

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
    DOCX_TEXT_SET_SCHEMA_ID,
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
    DOCX_PARAGRAPH_DELETE_SCHEMA_ID,
    output(DOCX_PARAGRAPH_DELETE_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.paragraph.setText',
    '문단 텍스트 설정',
    'Set paragraph text',
    DOCX_PARAGRAPH_SET_TEXT_SCHEMA_ID,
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
    DOCX_TABLE_SET_CELL_TEXT_SCHEMA_ID,
    output(DOCX_TABLE_SET_CELL_TEXT_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.table.insertRow',
    '표 행 추가',
    'Insert table row',
    DOCX_TABLE_INSERT_ROW_SCHEMA_ID,
    output(DOCX_TABLE_INSERT_ROW_SCHEMA_ID),
    EVIDENCE,
  ),
  entry(
    'docx.table.deleteRow',
    '표 행 삭제',
    'Delete table row',
    DOCX_TABLE_DELETE_ROW_SCHEMA_ID,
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
];

export const DOCX_FUNCTION_IDS = DOCX_FUNCTIONS.map((entryValue) => entryValue.identity.functionId);
