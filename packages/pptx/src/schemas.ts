/**
 * PPTX 함수 카탈로그 — 계약 레지스트리 항목과 입력 스키마.
 *
 * 함수 id 규칙: `<format>.<object>.<verb>`. 여기 없는 id는 실행되지 않는다.
 * 카탈로그는 빌드 타임 메타데이터이고, 실행 바인딩은 `PptxDocument`가 갖는다.
 */

import type { FunctionRegistryEntry, JsonSchema } from '@pkpilot0026/contracts';

export const PPTX_TEXT_SET_SCHEMA_ID = 'pptx.text.set/input@1';
export const PPTX_TEXT_SET_BATCH_SCHEMA_ID = 'pptx.text.setBatch/input@1';
export const PPTX_TEXT_FIND_SCHEMA_ID = 'pptx.text.find/input@1';
export const PPTX_TEXT_REPLACE_SCHEMA_ID = 'pptx.text.replace/input@1';
export const PPTX_SLIDE_INSPECT_SCHEMA_ID = 'pptx.slide.inspect/input@1';
export const PPTX_TEXT_SET_OUTPUT_SCHEMA_ID = 'pptx.text.set/output@1';
export const PPTX_TEXT_SET_BATCH_OUTPUT_SCHEMA_ID = 'pptx.text.setBatch/output@1';
export const PPTX_TEXT_FIND_OUTPUT_SCHEMA_ID = 'pptx.text.find/output@1';
export const PPTX_TEXT_REPLACE_OUTPUT_SCHEMA_ID = 'pptx.text.replace/output@1';
export const PPTX_SLIDE_INSPECT_OUTPUT_SCHEMA_ID = 'pptx.slide.inspect/output@1';
export const PPTX_CREATE_SCHEMA_ID = 'pptx.presentation.create/input@1';
export const PPTX_CREATE_OUTPUT_SCHEMA_ID = 'pptx.presentation.create/output@1';

const SLIDE_INDEX: JsonSchema = {
  type: 'integer',
  minimum: 1,
  title: 'slideIndex',
  description: 'p:sldIdLst 기준 1부터 시작하는 위치',
};

/** 런 하나의 텍스트 설정 요청. */
export const SET_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSetTextRequest',
  additionalProperties: false,
  required: ['slideIndex', 'paragraphIndex', 'runIndex', 'text'],
  properties: {
    slideIndex: SLIDE_INDEX,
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

/** 텍스트 검색 — 읽기 전용. */
export const FIND_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxFindTextRequest',
  additionalProperties: false,
  required: ['text'],
  properties: {
    text: { type: 'string', minLength: 1, maxLength: 32767 },
    exact: { type: 'boolean', description: '런 전체 텍스트와 정확히 일치할 때만 찾는다' },
    caseSensitive: { type: 'boolean', description: '기본 true' },
    slideIndex: SLIDE_INDEX,
    shapeId: { type: 'string' },
    limit: { type: 'integer', minimum: 1, maximum: 5000 },
  },
};

/** 런 내부 텍스트 치환 — 여러 런에 걸친 매치는 서식 보존을 위해 건너뛴다. */
export const REPLACE_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxReplaceTextRequest',
  additionalProperties: false,
  required: ['find', 'replace'],
  properties: {
    find: { type: 'string', minLength: 1, maxLength: 32767 },
    replace: { type: 'string', maxLength: 32767 },
    caseSensitive: { type: 'boolean', description: '기본 true' },
    slideIndex: SLIDE_INDEX,
    shapeId: { type: 'string' },
    maxReplacements: { type: 'integer', minimum: 0 },
    crossRun: { type: 'string', enum: ['skip', 'fail'], description: '기본 skip' },
  },
};

/** 슬라이드·도형 조회 — 읽기 전용. */
export const SLIDE_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSlideInspectRequest',
  additionalProperties: false,
  properties: {
    slideIndex: SLIDE_INDEX,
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

export const TEXT_FIND_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxFindTextValue',
  required: ['matches', 'total'],
  properties: {
    matches: { type: 'array' },
    total: { type: 'integer' },
    truncated: { type: 'boolean' },
  },
};

export const TEXT_REPLACE_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxReplaceTextValue',
  required: ['replacements', 'skipped', 'partsChanged'],
  properties: {
    replacements: { type: 'array' },
    skipped: { type: 'array' },
    partsChanged: { type: 'array' },
  },
};

export const SLIDE_INSPECT_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSlideInspectValue',
  required: ['slides'],
  properties: {
    slides: { type: 'array' },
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

const NAMESPACE = 'pkpilot.core.pptx';

function entry(
  functionId: string,
  ko: string,
  en: string,
  inputSchemaId: string,
  outputSchemaId: string,
  evidence: string[],
): FunctionRegistryEntry {
  return {
    identity: { functionId, version: '1.0.0', namespace: NAMESPACE, displayName: { en, ko } },
    documentFormats: ['pptx'],
    inputSchemaId,
    outputSchemaId,
    errorCodes: [...ERROR_CODES],
    preservation: 'byte-preserving',
    creates: false,
    evidence,
  };
}

export const PPTX_FUNCTIONS: FunctionRegistryEntry[] = [
  entry(
    'pptx.text.set',
    '런 텍스트 설정',
    'Set run text',
    PPTX_TEXT_SET_SCHEMA_ID,
    PPTX_TEXT_SET_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/preservation.test.ts', 'packages/pptx/test/export-reopen.test.ts'],
  ),
  entry(
    'pptx.text.setBatch',
    '여러 런 텍스트 설정',
    'Set text of several runs',
    PPTX_TEXT_SET_BATCH_SCHEMA_ID,
    PPTX_TEXT_SET_BATCH_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/preservation.test.ts'],
  ),
  entry(
    'pptx.text.find',
    '텍스트 검색',
    'Find text',
    PPTX_TEXT_FIND_SCHEMA_ID,
    PPTX_TEXT_FIND_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/text-replace.test.ts'],
  ),
  entry(
    'pptx.text.replace',
    '텍스트 치환',
    'Replace text',
    PPTX_TEXT_REPLACE_SCHEMA_ID,
    PPTX_TEXT_REPLACE_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/text-replace.test.ts'],
  ),
  entry(
    'pptx.slide.inspect',
    '슬라이드·도형 조회',
    'Inspect slides and shapes',
    PPTX_SLIDE_INSPECT_SCHEMA_ID,
    PPTX_SLIDE_INSPECT_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/inventory.test.ts'],
  ),
  {
    identity: {
      functionId: 'pptx.presentation.create',
      version: '1.0.0',
      namespace: 'pkpilot.core.pptx.create',
      displayName: { en: 'Create presentation', ko: '프레젠테이션 생성' },
    },
    documentFormats: ['pptx'],
    inputSchemaId: PPTX_CREATE_SCHEMA_ID,
    outputSchemaId: PPTX_CREATE_OUTPUT_SCHEMA_ID,
    errorCodes: ['INVALID_REQUEST', 'UNSUPPORTED_VALUE', 'INTERNAL'],
    preservation: 'semantic',
    creates: true,
    evidence: ['packages/pptx/test/create.test.ts', 'packages/pptx/test/export-reopen.test.ts'],
  },
];

/** CLI·Workbench가 함수 목록을 읽는 단일 지점. */
export const PPTX_FUNCTION_IDS = PPTX_FUNCTIONS.map((entryValue) => entryValue.identity.functionId);
