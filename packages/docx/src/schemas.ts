/**
 * DOCX 함수 카탈로그 — 계약 레지스트리 항목과 입력 스키마.
 */

import type { FunctionRegistryEntry, JsonSchema } from '@pkpilot0026/contracts';

export const DOCX_TEXT_SET_SCHEMA_ID = 'docx.text.set/input@1';
export const DOCX_TEXT_SET_OUTPUT_SCHEMA_ID = 'docx.text.set/output@1';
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

const ERROR_CODES = [
  'INVALID_PACKAGE',
  'INVALID_REQUEST',
  'PART_NOT_FOUND',
  'TARGET_NOT_FOUND',
  'AMBIGUOUS_TARGET',
  'UNSUPPORTED_VALUE',
  'UNSUPPORTED_FEATURE',
  'STALE_REVISION',
  'INTERNAL',
] as const;

export const DOCX_FUNCTIONS: FunctionRegistryEntry[] = [
  {
    identity: {
      functionId: 'docx.text.set',
      version: '1.0.0',
      namespace: 'pkpilot.core.docx',
      displayName: { en: 'Set run or table-cell text', ko: '런/표 셀 텍스트 설정' },
    },
    documentFormats: ['docx'],
    inputSchemaId: DOCX_TEXT_SET_SCHEMA_ID,
    outputSchemaId: DOCX_TEXT_SET_OUTPUT_SCHEMA_ID,
    errorCodes: [...ERROR_CODES],
    preservation: 'byte-preserving',
    creates: false,
    evidence: ['packages/docx/test/text-set.test.ts'],
  },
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
