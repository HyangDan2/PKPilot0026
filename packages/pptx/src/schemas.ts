/**
 * PPTX 함수 카탈로그 — 계약 레지스트리 항목과 입력 스키마.
 *
 * 함수 id 규칙: `<format>.<object>.<verb>`. 여기 없는 id는 실행되지 않는다.
 */

import type { FunctionRegistryEntry, JsonSchema } from '@pkpilot0026/contracts';

export const PPTX_TEXT_SET_SCHEMA_ID = 'pptx.text.set/input@1';
export const PPTX_TEXT_SET_BATCH_SCHEMA_ID = 'pptx.text.setBatch/input@1';
export const PPTX_TEXT_SET_OUTPUT_SCHEMA_ID = 'pptx.text.set/output@1';

/** 런 하나의 텍스트 설정 요청. */
export const SET_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSetTextRequest',
  additionalProperties: false,
  required: ['slideIndex', 'paragraphIndex', 'runIndex', 'text'],
  properties: {
    slideIndex: {
      type: 'integer',
      minimum: 1,
      title: 'slideIndex',
      description: 'p:sldIdLst 기준 1부터 시작하는 위치',
    },
    shapeId: { type: 'string', description: '감싸는 도형의 p:cNvPr@id' },
    paragraphIndex: { type: 'integer', minimum: 0 },
    runIndex: { type: 'integer', minimum: 0 },
    text: { type: 'string', maxLength: 32767 },
    expectedText: {
      type: 'string',
      description: '낙관적 잠금. 현재 텍스트와 다르면 STALE_REVISION',
    },
  },
};

/** 여러 런을 한 번에(원자적) 설정. */
export const SET_TEXTS_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSetTextsRequest',
  additionalProperties: false,
  required: ['operations'],
  properties: {
    operations: { type: 'array', items: SET_TEXT_INPUT_SCHEMA, minItems: 1 },
    atomicity: { type: 'string', enum: ['all-or-nothing', 'best-effort'] },
  },
};

export const TEXT_SET_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSetTextValue',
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
  'TARGET_NOT_FOUND',
  'AMBIGUOUS_TARGET',
  'UNSUPPORTED_VALUE',
  'UNSUPPORTED_FEATURE',
  'BATCH_CONFLICT',
  'STALE_REVISION',
  'INTERNAL',
] as const;

export const PPTX_FUNCTIONS: FunctionRegistryEntry[] = [
  {
    identity: {
      functionId: 'pptx.text.set',
      version: '1.0.0',
      namespace: 'pkpilot.core.pptx',
      displayName: { en: 'Set run text', ko: '런 텍스트 설정' },
    },
    documentFormats: ['pptx'],
    inputSchemaId: PPTX_TEXT_SET_SCHEMA_ID,
    outputSchemaId: PPTX_TEXT_SET_OUTPUT_SCHEMA_ID,
    errorCodes: [...ERROR_CODES],
    preservation: 'byte-preserving',
    creates: false,
    evidence: ['packages/pptx/test/text-set.test.ts'],
  },
  {
    identity: {
      functionId: 'pptx.text.setBatch',
      version: '1.0.0',
      namespace: 'pkpilot.core.pptx',
      displayName: { en: 'Set text of several runs', ko: '여러 런 텍스트 설정' },
    },
    documentFormats: ['pptx'],
    inputSchemaId: PPTX_TEXT_SET_BATCH_SCHEMA_ID,
    outputSchemaId: PPTX_TEXT_SET_OUTPUT_SCHEMA_ID,
    errorCodes: [...ERROR_CODES],
    preservation: 'byte-preserving',
    creates: false,
    evidence: ['packages/pptx/test/text-set-batch.test.ts'],
  },
  {
    identity: {
      functionId: 'pptx.presentation.create',
      version: '1.0.0',
      namespace: 'pkpilot.core.pptx.create',
      displayName: { en: 'Create presentation', ko: '프레젠테이션 생성' },
    },
    documentFormats: ['pptx'],
    inputSchemaId: 'pptx.presentation.create/input@1',
    outputSchemaId: 'pptx.presentation.create/output@1',
    errorCodes: ['INVALID_REQUEST', 'UNSUPPORTED_VALUE', 'INTERNAL'],
    preservation: 'semantic',
    creates: true,
    evidence: ['packages/pptx/test/create.test.ts'],
  },
];
