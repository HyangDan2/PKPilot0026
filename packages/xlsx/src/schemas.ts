/**
 * XLSX 함수 입출력 스키마 · 카탈로그 — Contract v1.1.0 R1.1 (Pickle B 구현).
 *
 * 기존 3함수(`xlsx.sheet.list`·`xlsx.sheet.read`·`xlsx.cell.set`)의 스키마 ID·필수 필드·모양은
 * v1.0.0 그대로 두고, 신규 17함수(범위 편집 5 · 시트 구조 3 · 히스토리/트랜잭션/배치 9)를
 * additive로 추가해 총 20함수가 된다.
 *
 * - `XLSX_FUNCTIONS`: 카탈로그(`FunctionRegistryEntry[]` 20) — `buildFormatManifest` 입력.
 * - `XLSX_INPUT_SCHEMAS` / `XLSX_OUTPUT_SCHEMAS`: manifest·실행이 함께 쓰는 실제 스키마 객체.
 * - `XLSX_FUNCTION_IDS`: 기존 export. 계약 v1.0.0(R1.0 동결) 동안에는 R1.0 3함수만 노출한다
 *   (R1.0 Gate A6·Capability Matrix 기대값 무회귀). A의 `feat/r11-a-contract-engine`이
 *   `CONTRACT_VERSION`을 '1.1.0'으로 올리면 카탈로그 20함수가 그대로 노출된다 — 전환 분기 1곳.
 */
import {
  CONTRACT_VERSION,
  type ErrorCode,
  type FunctionRegistryEntry,
  type InputSchema,
  type JsonSchema,
  type OutputSchema,
} from '@pkpilot0026/contracts';

/* ── 기존 v1.0.0 스키마 (바이트 동일 유지) ─────────────────────────── */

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

/* ── 신규 v1.1.0 스키마 (17함수) ───────────────────────────────────── */

const SHEET_NAME: JsonSchema = { type: 'string', minLength: 1, maxLength: 31 };
const RANGE_PATTERN = '^[A-Za-z]{1,3}[1-9][0-9]{0,6}(:[A-Za-z]{1,3}[1-9][0-9]{0,6})?$';
const RANGE: JsonSchema = { type: 'string', minLength: 2, maxLength: 21, pattern: RANGE_PATTERN };
const NON_NEGATIVE_INT: JsonSchema = { type: 'integer', minimum: 0 };
const STRING_ARRAY: JsonSchema = { type: 'array', items: { type: 'string' } };

const SHEETS_LIST_SCHEMA: JsonSchema = {
  type: 'array',
  items: {
    type: 'object',
    required: ['sheet', 'index'],
    additionalProperties: false,
    properties: { sheet: { type: 'string' }, index: NON_NEGATIVE_INT },
  },
};

const NULLABLE_BOOLEAN: JsonSchema = { oneOf: [{ type: 'boolean' }, { type: 'null' }] };
const NULLABLE_COLOR: JsonSchema = {
  oneOf: [{ type: 'string', pattern: '^#[0-9A-Fa-f]{6}$' }, { type: 'null' }],
};
const NULLABLE_NUM_FMT: JsonSchema = { oneOf: [{ type: 'string', minLength: 1, maxLength: 255 }, { type: 'null' }] };
const NULLABLE_ALIGN: JsonSchema = {
  oneOf: [{ type: 'string', enum: ['left', 'center', 'right', 'general'] }, { type: 'null' }],
};

/** `CellStylePatch` 7필드 parity (bold·italic·underline·color·fill·numFmt·align) — C1/C7 확장 없음. */
export const XLSX_CELL_STYLE_PATCH_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxCellStylePatch',
  additionalProperties: false,
  properties: {
    bold: NULLABLE_BOOLEAN,
    italic: NULLABLE_BOOLEAN,
    underline: NULLABLE_BOOLEAN,
    color: NULLABLE_COLOR,
    fill: NULLABLE_COLOR,
    numFmt: NULLABLE_NUM_FMT,
    align: NULLABLE_ALIGN,
  },
};

export const RANGE_SET_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.range.set/input@1',
  validationMode: 'strict',
  maxPayloadBytes: 1024 * 1024,
  schema: {
    type: 'object',
    title: 'XlsxRangeSetRequest',
    required: ['sheet', 'range', 'values'],
    additionalProperties: false,
    properties: {
      sheet: SHEET_NAME,
      range: RANGE,
      values: {
        type: 'array',
        minItems: 1,
        maxItems: 100000,
        items: { type: 'array', minItems: 1, maxItems: 16384, items: CELL_VALUE_SCHEMA },
      },
    },
  },
};

export const RANGE_CLEAR_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.range.clear/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxRangeClearRequest',
    required: ['sheet', 'range'],
    additionalProperties: false,
    properties: {
      sheet: SHEET_NAME,
      range: RANGE,
      what: { type: 'string', enum: ['all', 'contents', 'styles'] },
    },
  },
};

export const RANGE_STYLE_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.range.style/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxRangeStyleRequest',
    required: ['sheet', 'range', 'style'],
    additionalProperties: false,
    properties: {
      sheet: SHEET_NAME,
      range: RANGE,
      style: XLSX_CELL_STYLE_PATCH_SCHEMA,
    },
  },
};

export const RANGE_MERGE_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.range.merge/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxRangeMergeRequest',
    required: ['sheet', 'range'],
    additionalProperties: false,
    properties: { sheet: SHEET_NAME, range: RANGE },
  },
};

export const RANGE_UNMERGE_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.range.unmerge/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxRangeUnmergeRequest',
    required: ['sheet', 'range'],
    additionalProperties: false,
    properties: { sheet: SHEET_NAME, range: RANGE },
  },
};

export const SHEET_ADD_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.sheet.add/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxSheetAddRequest',
    additionalProperties: false,
    properties: {
      name: { type: 'string', maxLength: 255 },
      index: { type: 'integer', minimum: 0, maximum: 1048576 },
    },
  },
};

export const SHEET_RENAME_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.sheet.rename/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxSheetRenameRequest',
    required: ['sheet', 'name'],
    additionalProperties: false,
    properties: { sheet: SHEET_NAME, name: { type: 'string', maxLength: 255 } },
  },
};

export const SHEET_REMOVE_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.sheet.remove/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxSheetRemoveRequest',
    required: ['sheet'],
    additionalProperties: false,
    properties: { sheet: SHEET_NAME },
  },
};

export const EMPTY_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.history.state/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxEmptyRequest',
    additionalProperties: false,
    properties: {},
  },
};

function emptyInput(schemaId: string, title: string): InputSchema {
  return {
    schemaId,
    validationMode: 'strict',
    schema: { type: 'object', title, additionalProperties: false, properties: {} },
  };
}

export const HISTORY_UNDO_INPUT_SCHEMA: InputSchema = emptyInput('xlsx.history.undo/input@1', 'XlsxUndoRequest');
export const HISTORY_REDO_INPUT_SCHEMA: InputSchema = emptyInput('xlsx.history.redo/input@1', 'XlsxRedoRequest');
export const TRANSACTION_BEGIN_INPUT_SCHEMA: InputSchema = emptyInput(
  'xlsx.transaction.begin/input@1',
  'XlsxTransactionBeginRequest',
);

export const TRANSACTION_APPLY_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.transaction.apply/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxTransactionApplyRequest',
    required: ['transactionId', 'functionId', 'request'],
    additionalProperties: false,
    properties: {
      transactionId: { type: 'string', minLength: 1, maxLength: 128 },
      operationId: { type: 'string', minLength: 1, maxLength: 128 },
      functionId: { type: 'string', minLength: 1, maxLength: 128 },
      request: { type: 'object', additionalProperties: true },
      expectedRevision: { type: 'string', minLength: 1, maxLength: 128 },
    },
  },
};

export const TRANSACTION_COMMIT_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.transaction.commit/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxTransactionIdRequest',
    required: ['transactionId'],
    additionalProperties: false,
    properties: { transactionId: { type: 'string', minLength: 1, maxLength: 128 } },
  },
};

export const TRANSACTION_ABORT_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.transaction.abort/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxTransactionAbortRequest',
    required: ['transactionId'],
    additionalProperties: false,
    properties: { transactionId: { type: 'string', minLength: 1, maxLength: 128 } },
  },
};

export const TRANSACTION_STATUS_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.transaction.status/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxTransactionStatusRequest',
    additionalProperties: false,
    properties: { transactionId: { type: 'string', minLength: 1, maxLength: 128 } },
  },
};

export const BATCH_EXECUTE_INPUT_SCHEMA: InputSchema = {
  schemaId: 'xlsx.batch.execute/input@1',
  validationMode: 'strict',
  schema: {
    type: 'object',
    title: 'XlsxBatchExecuteRequest',
    required: ['operations'],
    additionalProperties: false,
    properties: {
      batchId: { type: 'string', minLength: 1, maxLength: 128 },
      atomicity: { type: 'string', enum: ['all-or-nothing', 'best-effort'] },
      conflictScope: { type: 'string', enum: ['object', 'part'] },
      operations: {
        type: 'array',
        minItems: 1,
        maxItems: 500,
        items: {
          type: 'object',
          required: ['operationId', 'functionId', 'request'],
          additionalProperties: false,
          properties: {
            operationId: { type: 'string', minLength: 1, maxLength: 128 },
            functionId: { type: 'string', minLength: 1, maxLength: 128 },
            request: { type: 'object', additionalProperties: true },
            expectedRevision: { type: 'string', minLength: 1, maxLength: 128 },
          },
        },
      },
    },
  },
};

/* ── 출력 값 스키마 ────────────────────────────────────────────────── */

const RANGE_SET_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeSetResult',
  required: ['sheet', 'range', 'rows', 'cols', 'cells', 'skipped'],
  properties: {
    sheet: { type: 'string' },
    range: { type: 'string' },
    rows: NON_NEGATIVE_INT,
    cols: NON_NEGATIVE_INT,
    cells: NON_NEGATIVE_INT,
    skipped: NON_NEGATIVE_INT,
  },
};

const RANGE_CELLS_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeCellsResult',
  required: ['sheet', 'range', 'cells', 'skipped'],
  properties: {
    sheet: { type: 'string' },
    range: { type: 'string' },
    cells: NON_NEGATIVE_INT,
    skipped: NON_NEGATIVE_INT,
  },
};

const RANGE_MERGE_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeMergeResult',
  required: ['sheet', 'range', 'merges'],
  properties: { sheet: { type: 'string' }, range: { type: 'string' }, merges: STRING_ARRAY },
};

const RANGE_UNMERGE_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeUnmergeResult',
  required: ['sheet', 'range', 'removed', 'merges'],
  properties: {
    sheet: { type: 'string' },
    range: { type: 'string' },
    removed: STRING_ARRAY,
    merges: STRING_ARRAY,
  },
};

const SHEET_ADD_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetAddResult',
  required: ['sheet', 'index', 'sheets'],
  properties: { sheet: { type: 'string' }, index: NON_NEGATIVE_INT, sheets: SHEETS_LIST_SCHEMA },
};

const SHEET_RENAME_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetRenameResult',
  required: ['from', 'sheet', 'sheets'],
  properties: { from: { type: 'string' }, sheet: { type: 'string' }, sheets: SHEETS_LIST_SCHEMA },
};

const SHEET_REMOVE_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetRemoveResult',
  required: ['removed', 'sheets'],
  properties: { removed: { type: 'string' }, sheets: SHEETS_LIST_SCHEMA },
};

const HISTORY_STATE_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'HistoryState',
  required: ['canUndo', 'canRedo', 'undoDepth', 'redoDepth', 'revision'],
  properties: {
    canUndo: { type: 'boolean' },
    canRedo: { type: 'boolean' },
    undoDepth: NON_NEGATIVE_INT,
    redoDepth: NON_NEGATIVE_INT,
    revision: { type: 'string' },
    undoLabel: { type: 'string' },
    redoLabel: { type: 'string' },
  },
};

const UNDO_REDO_RESULT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'UndoRedoResult',
  required: ['ok', 'direction', 'revisionBefore', 'revisionAfter', 'changedParts', 'history'],
  properties: {
    ok: { type: 'boolean' },
    direction: { type: 'string', enum: ['undo', 'redo'] },
    revisionBefore: { type: 'string' },
    revisionAfter: { type: 'string' },
    changedParts: STRING_ARRAY,
    history: HISTORY_STATE_SCHEMA,
    error: {
      type: 'object',
      required: ['code', 'message'],
      properties: { code: { type: 'string' }, message: { type: 'string' } },
    },
    label: { type: 'string' },
    functionId: { type: 'string' },
    targetRef: { type: 'string' },
  },
};

const TRANSACTION_STAGING_ENTRY_SCHEMA: JsonSchema = {
  type: 'object',
  required: ['operationId', 'functionId', 'ok', 'revisionAfter', 'changedParts'],
  properties: {
    operationId: { type: 'string' },
    functionId: { type: 'string' },
    ok: { type: 'boolean' },
    revisionAfter: { type: 'string' },
    changedParts: STRING_ARRAY,
    error: { type: 'object', additionalProperties: true },
  },
};

const TRANSACTION_STATUS_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'TransactionStatus',
  required: [
    'transactionId',
    'state',
    'baseRevision',
    'currentRevision',
    'staged',
    'stagedCount',
    'failedCount',
    'changedParts',
  ],
  properties: {
    transactionId: { type: 'string' },
    state: { type: 'string', enum: ['open', 'committed', 'aborted'] },
    baseRevision: { type: 'string' },
    currentRevision: { type: 'string' },
    staged: { type: 'array', items: TRANSACTION_STAGING_ENTRY_SCHEMA },
    stagedCount: NON_NEGATIVE_INT,
    failedCount: NON_NEGATIVE_INT,
    changedParts: STRING_ARRAY,
  },
};

const TRANSACTION_COMMIT_RESULT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'TransactionCommitResult',
  required: [
    'ok',
    'transactionId',
    'state',
    'revisionBefore',
    'revisionAfter',
    'changedParts',
    'operations',
    'failedOperations',
    'undoPointCreated',
  ],
  properties: {
    ok: { type: 'boolean' },
    transactionId: { type: 'string' },
    state: { type: 'string', enum: ['open', 'committed', 'aborted'] },
    revisionBefore: { type: 'string' },
    revisionAfter: { type: 'string' },
    changedParts: STRING_ARRAY,
    operations: NON_NEGATIVE_INT,
    failedOperations: NON_NEGATIVE_INT,
    undoPointCreated: { type: 'boolean' },
  },
};

/** `transactionId` 없음 = `{transactions:[...]}`, 있음 = `TransactionStatus` — oneOf 단일 계약. */
const TRANSACTION_STATUS_OUTPUT_SCHEMA: JsonSchema = {
  oneOf: [
    TRANSACTION_STATUS_SCHEMA,
    {
      type: 'object',
      title: 'TransactionStatusList',
      required: ['transactions'],
      properties: { transactions: { type: 'array', items: TRANSACTION_STATUS_SCHEMA } },
    },
  ],
};

const BATCH_RESULT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'BatchResult',
  required: ['batchId', 'results', 'committed', 'revisionBefore', 'revisionAfter', 'changedParts'],
  properties: {
    batchId: { type: 'string' },
    results: { type: 'array', items: { type: 'object', additionalProperties: true } },
    committed: { type: 'boolean' },
    revisionBefore: { type: 'string' },
    revisionAfter: { type: 'string' },
    changedParts: STRING_ARRAY,
    skipped: STRING_ARRAY,
  },
};

const ANY_OBJECT: JsonSchema = { type: 'object', additionalProperties: true };

/* ── 스키마 레지스트리 (manifest·실행 공용) ─────────────────────────── */

export const XLSX_INPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = {
  [SET_CELL_INPUT_SCHEMA.schemaId]: SET_CELL_INPUT_SCHEMA.schema,
  [READ_RANGE_INPUT_SCHEMA.schemaId]: READ_RANGE_INPUT_SCHEMA.schema,
  [LIST_SHEETS_INPUT_SCHEMA.schemaId]: LIST_SHEETS_INPUT_SCHEMA.schema,
  [RANGE_SET_INPUT_SCHEMA.schemaId]: RANGE_SET_INPUT_SCHEMA.schema,
  [RANGE_CLEAR_INPUT_SCHEMA.schemaId]: RANGE_CLEAR_INPUT_SCHEMA.schema,
  [RANGE_STYLE_INPUT_SCHEMA.schemaId]: RANGE_STYLE_INPUT_SCHEMA.schema,
  [RANGE_MERGE_INPUT_SCHEMA.schemaId]: RANGE_MERGE_INPUT_SCHEMA.schema,
  [RANGE_UNMERGE_INPUT_SCHEMA.schemaId]: RANGE_UNMERGE_INPUT_SCHEMA.schema,
  [SHEET_ADD_INPUT_SCHEMA.schemaId]: SHEET_ADD_INPUT_SCHEMA.schema,
  [SHEET_RENAME_INPUT_SCHEMA.schemaId]: SHEET_RENAME_INPUT_SCHEMA.schema,
  [SHEET_REMOVE_INPUT_SCHEMA.schemaId]: SHEET_REMOVE_INPUT_SCHEMA.schema,
  [HISTORY_UNDO_INPUT_SCHEMA.schemaId]: HISTORY_UNDO_INPUT_SCHEMA.schema,
  [HISTORY_REDO_INPUT_SCHEMA.schemaId]: HISTORY_REDO_INPUT_SCHEMA.schema,
  [EMPTY_INPUT_SCHEMA.schemaId]: EMPTY_INPUT_SCHEMA.schema,
  [TRANSACTION_BEGIN_INPUT_SCHEMA.schemaId]: TRANSACTION_BEGIN_INPUT_SCHEMA.schema,
  [TRANSACTION_APPLY_INPUT_SCHEMA.schemaId]: TRANSACTION_APPLY_INPUT_SCHEMA.schema,
  [TRANSACTION_COMMIT_INPUT_SCHEMA.schemaId]: TRANSACTION_COMMIT_INPUT_SCHEMA.schema,
  [TRANSACTION_ABORT_INPUT_SCHEMA.schemaId]: TRANSACTION_ABORT_INPUT_SCHEMA.schema,
  [TRANSACTION_STATUS_INPUT_SCHEMA.schemaId]: TRANSACTION_STATUS_INPUT_SCHEMA.schema,
  [BATCH_EXECUTE_INPUT_SCHEMA.schemaId]: BATCH_EXECUTE_INPUT_SCHEMA.schema,
};

export const XLSX_OUTPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = {
  'xlsx.sheet.list/output@1': {
    type: 'object',
    required: ['sheets'],
    properties: { sheets: SHEETS_LIST_SCHEMA },
  },
  'xlsx.sheet.read/output@1': RANGE_VIEW_SCHEMA.schema,
  'xlsx.cell.set/output@1': CELL_REF_SCHEMA.schema,
  'xlsx.range.set/output@1': RANGE_SET_OUTPUT_SCHEMA,
  'xlsx.range.clear/output@1': RANGE_CELLS_OUTPUT_SCHEMA,
  'xlsx.range.style/output@1': RANGE_CELLS_OUTPUT_SCHEMA,
  'xlsx.range.merge/output@1': RANGE_MERGE_OUTPUT_SCHEMA,
  'xlsx.range.unmerge/output@1': RANGE_UNMERGE_OUTPUT_SCHEMA,
  'xlsx.sheet.add/output@1': SHEET_ADD_OUTPUT_SCHEMA,
  'xlsx.sheet.rename/output@1': SHEET_RENAME_OUTPUT_SCHEMA,
  'xlsx.sheet.remove/output@1': SHEET_REMOVE_OUTPUT_SCHEMA,
  'xlsx.history.undo/output@1': UNDO_REDO_RESULT_SCHEMA,
  'xlsx.history.redo/output@1': UNDO_REDO_RESULT_SCHEMA,
  'xlsx.history.state/output@1': HISTORY_STATE_SCHEMA,
  'xlsx.transaction.begin/output@1': TRANSACTION_STATUS_SCHEMA,
  'xlsx.transaction.apply/output@1': ANY_OBJECT,
  'xlsx.transaction.commit/output@1': TRANSACTION_COMMIT_RESULT_SCHEMA,
  'xlsx.transaction.abort/output@1': TRANSACTION_COMMIT_RESULT_SCHEMA,
  'xlsx.transaction.status/output@1': TRANSACTION_STATUS_OUTPUT_SCHEMA,
  'xlsx.batch.execute/output@1': BATCH_RESULT_SCHEMA,
};

/* ── 카탈로그 (20함수) ──────────────────────────────────────────────── */

const NAMESPACE = 'pkpilot.core.xlsx';
const ERROR_CODES: ErrorCode[] = [
  'INVALID_PACKAGE',
  'INVALID_REQUEST',
  'PART_NOT_FOUND',
  'TARGET_NOT_FOUND',
  'UNSUPPORTED_VALUE',
  'UNSUPPORTED_FEATURE',
  'BATCH_CONFLICT',
  'STALE_REVISION',
  'LIMIT_EXCEEDED',
  'INTERNAL',
];

const CONTRACT_R11_EVIDENCE = ['packages/xlsx/test/xlsx-contract-r11.test.ts'];
const CONTRACT_R10_EVIDENCE = ['tests/support/xlsx-contract.ts'];

function entry(
  functionId: string,
  ko: string,
  en: string,
  inputSchemaId: string,
  evidence: string[],
): FunctionRegistryEntry {
  return {
    identity: { functionId, version: '1.0.0', namespace: NAMESPACE, displayName: { en, ko } },
    documentFormats: ['xlsx'],
    inputSchemaId,
    outputSchemaId: `${functionId}/output@1`,
    errorCodes: [...ERROR_CODES],
    preservation: 'part-preserving',
    creates: false,
    evidence,
  };
}


export const XLSX_FUNCTIONS: FunctionRegistryEntry[] = [
  entry('xlsx.sheet.list', '시트 목록', 'List sheets', LIST_SHEETS_INPUT_SCHEMA.schemaId, CONTRACT_R10_EVIDENCE),
  entry('xlsx.sheet.read', '시트 읽기', 'Read sheet', READ_RANGE_INPUT_SCHEMA.schemaId, CONTRACT_R10_EVIDENCE),
  entry('xlsx.cell.set', '셀 값 설정', 'Set cell value', SET_CELL_INPUT_SCHEMA.schemaId, CONTRACT_R10_EVIDENCE),
  entry('xlsx.range.set', '범위 값 설정', 'Set range values', RANGE_SET_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.range.clear', '범위 지우기', 'Clear range', RANGE_CLEAR_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.range.style', '범위 서식 적용', 'Style range', RANGE_STYLE_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.range.merge', '셀 병합', 'Merge range', RANGE_MERGE_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.range.unmerge', '병합 해제', 'Unmerge range', RANGE_UNMERGE_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.sheet.add', '시트 추가', 'Add sheet', SHEET_ADD_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.sheet.rename', '시트 이름 변경', 'Rename sheet', SHEET_RENAME_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.sheet.remove', '시트 삭제', 'Remove sheet', SHEET_REMOVE_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.history.undo', '되돌리기', 'Undo', HISTORY_UNDO_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.history.redo', '다시하기', 'Redo', HISTORY_REDO_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.history.state', '히스토리 상태', 'History state', EMPTY_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.transaction.begin', '트랜잭션 시작', 'Begin transaction', TRANSACTION_BEGIN_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.transaction.apply', '트랜잭션 적용', 'Apply transaction step', TRANSACTION_APPLY_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.transaction.commit', '트랜잭션 커밋', 'Commit transaction', TRANSACTION_COMMIT_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.transaction.abort', '트랜잭션 중단', 'Abort transaction', TRANSACTION_ABORT_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.transaction.status', '트랜잭션 상태', 'Transaction status', TRANSACTION_STATUS_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
  entry('xlsx.batch.execute', '배치 실행', 'Execute batch', BATCH_EXECUTE_INPUT_SCHEMA.schemaId, CONTRACT_R11_EVIDENCE),
];

/** 카탈로그 20함수의 함수 id (single source). */
export const XLSX_CATALOG_FUNCTION_IDS: readonly string[] = XLSX_FUNCTIONS.map(
  (entryValue) => entryValue.identity.functionId,
);

const R10_XLSX_FUNCTION_IDS = ['xlsx.sheet.list', 'xlsx.sheet.read', 'xlsx.cell.set'] as const;

/**
 * R1.0 Gate A6·Capability Matrix 기대값과의 무회귀 전환 게이트.
 * 계약 v1.0.0(R1.0 동결) 동안에는 R1.0 3함수만, A가 CONTRACT_VERSION을 1.1.0으로 올리면
 * 카탈로그 20함수 전체를 노출한다.
 */
export const XLSX_FUNCTION_IDS: readonly string[] =
  CONTRACT_VERSION === '1.0.0' ? [...R10_XLSX_FUNCTION_IDS] : XLSX_CATALOG_FUNCTION_IDS;
