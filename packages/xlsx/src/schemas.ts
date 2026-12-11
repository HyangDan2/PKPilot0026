/**
 * XLSX 함수 입출력 스키마 — 계약 `InputSchema`/`OutputSchema` (CC-02).
 *
 * 쓰기 경로(`xlsx.cell.set`)는 이 스키마를 통과해야만 파트를 건드린다.
 * `cellValue`는 계약 `CellValue`의 태그드 유니언과 같은 모양이다.
 */
import type { InputSchema, JsonSchema, OutputSchema } from '@pkpilot0026/contracts';

// 계약 검증기는 `type`이 없는 스키마를 통과시키지 않는다. 값 페이로드(value·result)는
// 여기서 모양만 보고, kind별 타입은 엔진이 INVALID_REQUEST/UNSUPPORTED_VALUE로 판정한다.
const CELL_VALUE_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'CellValue',
  description: '태그드 셀 값 — empty/string/number/boolean/formula',
  required: ['kind'],
  properties: {
    kind: { type: 'string', enum: ['empty', 'string', 'number', 'boolean', 'error', 'formula'] },
    formula: { type: 'string' },
  },
};

export const SET_CELL_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.cell.set/input@1',
  validationMode: 'strict',
  maxPayloadBytes: 64 * 1024,
  schema: {
    type: 'object',
    title: 'XlsxCellSetRequest',
    required: ['sheet', 'address', 'value'],
    additionalProperties: false,
    properties: {
      sheet: { type: 'string', minLength: 1, maxLength: 31 },
      address: { type: 'string', minLength: 2, maxLength: 10, pattern: '^[A-Za-z]{1,3}[1-9][0-9]{0,6}$' },
      value: CELL_VALUE_SCHEMA,
    },
  },
};

export const READ_RANGE_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.sheet.read/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxRangeReadRequest',
    required: ['sheet'],
    additionalProperties: false,
    properties: {
      sheet: { type: 'string', minLength: 1, maxLength: 31 },
    },
  },
};

export const LIST_SHEETS_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.sheet.list/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxSheetListRequest',
    additionalProperties: false,
    properties: {},
  },
};

export const RANGE_VIEW_SCHEMA: OutputSchema = {
  schemaId: 'xlsx.range.view@1',
  schema: {
    type: 'object',
    required: ['sheet', 'address', 'rows'],
    properties: {
      sheet: { type: 'string' },
      address: { type: 'string' },
      rows: { type: 'array', items: { type: 'array', items: CELL_VALUE_SCHEMA } },
    },
  },
  returnsDocument: false,
};

export const CELL_REF_SCHEMA: OutputSchema = {
  schemaId: 'xlsx.cell.ref@1',
  schema: {
    type: 'object',
    required: ['sheet', 'address'],
    properties: { sheet: { type: 'string' }, address: { type: 'string' } },
  },
  returnsDocument: false,
};
