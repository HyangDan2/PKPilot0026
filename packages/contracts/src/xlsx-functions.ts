/**
 * XLSX 함수 카탈로그·스키마 틀 — Contract v1.1.0 (R1.1, 승인 `#issuecomment-7887858525`).
 *
 * 계약 v1.1.0은 XLSX 함수를 3개에서 20개로 늘린다(기존 3 + 신규 17). 이 파일은 그중
 * **계약측 정본(스키마 ID·JSON Schema·카탈로그 항목)** 이다. 실행 구현은 B 소유
 * `packages/xlsx`가 연결하며, `packages/core#buildFormatManifest`로 `XLSX_MANIFEST`를 만든다.
 *
 * 스키마 ID 규칙은 기존과 같다: `<functionId>/input@1`, `<functionId>/output@1`.
 * 기존 3함수(`xlsx.sheet.list`·`xlsx.sheet.read`·`xlsx.cell.set`)의 입력 스키마는
 * `packages/xlsx/src/schemas.ts`의 v1.0.0 스키마와 **같은 내용**을 그대로 옮긴 것이다(불변).
 */
import type { FunctionRegistryEntry } from './registry.js';
import type { JsonSchema } from './schema.js';
import type { ErrorCode } from './errors.js';

const XLSX_ERROR_CODES: ErrorCode[] = [
  'INVALID_PACKAGE',
  'INVALID_REQUEST',
  'PART_NOT_FOUND',
  'TARGET_NOT_FOUND',
  'AMBIGUOUS_TARGET',
  'UNSUPPORTED_VALUE',
  'UNSUPPORTED_FEATURE',
  'BATCH_CONFLICT',
  'STALE_REVISION',
  'LIMIT_EXCEEDED',
  'INTERNAL',
];

const SHEET_NAME: JsonSchema = { type: 'string', minLength: 1, maxLength: 31 };
const A1_RANGE_PATTERN = '^[A-Za-z]{1,3}[1-9][0-9]{0,6}(:[A-Za-z]{1,3}[1-9][0-9]{0,6})?$';
const A1_CELL_PATTERN = '^[A-Za-z]{1,3}[1-9][0-9]{0,6}$';

const CELL_VALUE_KINDS = ['empty', 'string', 'number', 'boolean', 'error', 'formula'] as const;
const CELL_VALUE_SCALAR: JsonSchema = { oneOf: [{ type: 'string' }, { type: 'number' }, { type: 'boolean' }] };

/**
 * 태그드 셀 값 — 계약 타입 `CellValue`(`xlsx.ts`: `formula.result?: CellValue`)와 같은 모양이다.
 *
 * `formula.result`가 태그드 `CellValue`이므로 스키마도 같은 모양으로 받는다. 검증기에는 `$ref`가
 * 없어 재귀를 유한 깊이로 펼친다 — 실제 셀 캐시 결과는 스칼라(`{kind:'string'|'number'|'boolean'|'empty'}`)라
 * 깊이 2면 계약 타입의 중첩 수식 결과까지 받고, 그 아래는 열어 둔다(추가 판정 없음).
 */
function taggedCellValueSchema(depth: number, root = false): JsonSchema {
  const properties: Record<string, JsonSchema> = {
    kind: { type: 'string', enum: [...CELL_VALUE_KINDS] },
    value: CELL_VALUE_SCALAR,
    formula: { type: 'string' },
  };
  if (depth > 0) properties.result = taggedCellValueSchema(depth - 1);
  return {
    type: 'object',
    title: 'CellValue',
    ...(root
      ? {
          description:
            '태그드 셀 값 — 계약 CellValue와 같은 모양(empty/string/number/boolean/error/formula). formula.result는 태그드 CellValue다. kind:error 쓰기는 UNSUPPORTED_VALUE.',
        }
      : {}),
    required: ['kind'],
    properties,
  };
}

const CELL_VALUE: JsonSchema = taggedCellValueSchema(2, true);

const NULLABLE = (schema: JsonSchema): JsonSchema => ({ oneOf: [schema, { type: 'null' }] });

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

/* ── 입력 스키마 ─────────────────────────────────────────────────────── */

// 기존 3함수(v1.0.0 그대로) — packages/xlsx/src/schemas.ts와 같은 내용.
const CELL_SET_VALUE: JsonSchema = {
  type: 'object',
  title: 'CellValue',
  description: '태그드 셀 값 — empty/string/number/boolean/formula',
  required: ['kind'],
  properties: {
    kind: { type: 'string', enum: ['empty', 'string', 'number', 'boolean', 'error', 'formula'] },
    formula: { type: 'string' },
  },
};

export const XLSX_SHEET_LIST_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetListRequest',
  additionalProperties: false,
  properties: {},
};

export const XLSX_SHEET_READ_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeReadRequest',
  required: ['sheet'],
  additionalProperties: false,
  properties: {
    sheet: { type: 'string', minLength: 1, maxLength: 31 },
  },
};

export const XLSX_CELL_SET_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxCellSetRequest',
  required: ['sheet', 'address', 'value'],
  additionalProperties: false,
  properties: {
    sheet: { type: 'string', minLength: 1, maxLength: 31 },
    address: { type: 'string', minLength: 2, maxLength: 10, pattern: A1_CELL_PATTERN },
    value: CELL_SET_VALUE,
  },
};

export const XLSX_RANGE_SET_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeSetRequest',
  required: ['sheet', 'range', 'values'],
  additionalProperties: false,
  properties: {
    sheet: SHEET_NAME,
    range: { type: 'string', pattern: A1_RANGE_PATTERN },
    values: { type: 'array', items: { type: 'array', items: CELL_VALUE } },
  },
};

export const XLSX_RANGE_CLEAR_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeClearRequest',
  required: ['sheet', 'range'],
  additionalProperties: false,
  properties: {
    sheet: SHEET_NAME,
    range: { type: 'string', pattern: A1_RANGE_PATTERN },
    what: { type: 'string', enum: ['all', 'contents', 'styles'] },
  },
};

export const XLSX_RANGE_STYLE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeStyleRequest',
  required: ['sheet', 'range', 'style'],
  additionalProperties: false,
  properties: {
    sheet: SHEET_NAME,
    range: { type: 'string', pattern: A1_RANGE_PATTERN },
    style: {
      type: 'object',
      title: 'CellStylePatch',
      description:
        'CellStylePatch 10필드(bold·italic·underline·color·fill·numFmt·align·fontFamily·fontSizePt·border). 생략=유지, null=해제. align의 general은 null과 같은 해제. ' +
        'fontFamily·fontSizePt는 워크북 기본 글꼴과 다른 값만 모델에 남는다. border는 네 면(위·오른쪽·아래·왼쪽) 기본 테두리다.',
      additionalProperties: false,
      properties: {
        bold: NULLABLE({ type: 'boolean' }),
        italic: NULLABLE({ type: 'boolean' }),
        underline: NULLABLE({ type: 'boolean' }),
        color: NULLABLE({ type: 'string', pattern: '^#[0-9A-Fa-f]{6}$' }),
        fill: NULLABLE({ type: 'string', pattern: '^#[0-9A-Fa-f]{6}$' }),
        numFmt: NULLABLE({ type: 'string', maxLength: 64 }),
        align: NULLABLE({ type: 'string', enum: ['left', 'center', 'right', 'general'] }),
        fontFamily: NULLABLE({ type: 'string', minLength: 1, maxLength: 64 }),
        fontSizePt: NULLABLE({ type: 'number', minimum: 1, maximum: 409 }),
        border: {
          oneOf: [
            {
              type: 'object',
              title: 'CellBorderPatch',
              additionalProperties: false,
              properties: {
                all: NULLABLE({ type: 'string', enum: ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double'] }),
                top: NULLABLE({ type: 'string', enum: ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double'] }),
                right: NULLABLE({ type: 'string', enum: ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double'] }),
                bottom: NULLABLE({ type: 'string', enum: ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double'] }),
                left: NULLABLE({ type: 'string', enum: ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double'] }),
                color: NULLABLE({ type: 'string', pattern: '^#[0-9A-Fa-f]{6}$' }),
              },
            },
            { type: 'null' },
          ],
        },
      },
    },
  },
};

export const XLSX_RANGE_MERGE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeMergeRequest',
  required: ['sheet', 'range'],
  additionalProperties: false,
  properties: {
    sheet: SHEET_NAME,
    range: { type: 'string', pattern: A1_RANGE_PATTERN },
  },
};

export const XLSX_RANGE_UNMERGE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeUnmergeRequest',
  required: ['sheet', 'range'],
  additionalProperties: false,
  properties: {
    sheet: SHEET_NAME,
    range: { type: 'string', pattern: A1_RANGE_PATTERN },
  },
};

export const XLSX_SHEET_ADD_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetAddRequest',
  additionalProperties: false,
  properties: {
    name: { type: 'string', maxLength: 64 },
    index: { type: 'integer', minimum: 0 },
  },
};

export const XLSX_SHEET_RENAME_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetRenameRequest',
  required: ['sheet', 'name'],
  additionalProperties: false,
  properties: {
    sheet: SHEET_NAME,
    name: { type: 'string', minLength: 1, maxLength: 31 },
  },
};

export const XLSX_SHEET_REMOVE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetRemoveRequest',
  required: ['sheet'],
  additionalProperties: false,
  properties: { sheet: SHEET_NAME },
};

/** R1.3 Contract v1.3.0 — 행·열 삽입/삭제 입력(1부터 시작하는 인덱스). */
const SHIFT_BASE_PROPERTIES = {
  sheet: SHEET_NAME,
  at: { type: 'integer', minimum: 1, maximum: 1048576, description: '1부터 시작하는 행(또는 열) 번호' },
  count: { type: 'integer', minimum: 1, maximum: 1000, description: '기본값 1' },
} as const;

export const XLSX_ROWS_INSERT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRowsInsertRequest',
  required: ['sheet', 'at'],
  additionalProperties: false,
  properties: { ...SHIFT_BASE_PROPERTIES },
};

export const XLSX_ROWS_DELETE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxRowsDeleteRequest',
  required: ['sheet', 'at'],
  additionalProperties: false,
  properties: { ...SHIFT_BASE_PROPERTIES },
};

export const XLSX_COLS_INSERT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxColsInsertRequest',
  required: ['sheet', 'at'],
  additionalProperties: false,
  properties: { ...SHIFT_BASE_PROPERTIES },
};

export const XLSX_COLS_DELETE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxColsDeleteRequest',
  required: ['sheet', 'at'],
  additionalProperties: false,
  properties: { ...SHIFT_BASE_PROPERTIES },
};

export const XLSX_EMPTY_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxEmptyRequest',
  additionalProperties: false,
  properties: {},
};

/** R1.2 · Contract v1.2.0 — `xlsx.styles.compact` 입력. */
export const XLSX_STYLES_COMPACT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxStylesCompactRequest',
  additionalProperties: false,
  properties: {
    dryRun: { type: 'boolean', description: 'true면 계산만 하고 파트를 쓰지 않는다' },
  },
};

export const XLSX_IMAGE_REPLACE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxImageReplaceRequest',
  required: ['partName', 'dataBase64'],
  additionalProperties: false,
  properties: {
    partName: { type: 'string', minLength: 1, maxLength: 256 },
    dataBase64: { type: 'string', minLength: 1, maxLength: 48_000_000 },
    mimeType: { type: 'string', enum: ['image/png', 'image/jpeg'] },
  },
};

export const XLSX_IMAGE_INSERT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxImageInsertRequest',
  required: ['sheet', 'dataBase64'],
  additionalProperties: false,
  properties: {
    sheet: SHEET_NAME,
    dataBase64: { type: 'string', minLength: 1, maxLength: 48_000_000 },
    mimeType: { type: 'string', enum: ['image/png', 'image/jpeg'] },
    fromCol: { type: 'integer', minimum: 0, maximum: 16383 },
    fromRow: { type: 'integer', minimum: 0, maximum: 1048575 },
    toCol: { type: 'integer', minimum: 0, maximum: 16383 },
    toRow: { type: 'integer', minimum: 0, maximum: 1048575 },
    name: { type: 'string', minLength: 1, maxLength: 128 },
  },
};

export const XLSX_TRANSACTION_APPLY_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxTransactionApplyRequest',
  required: ['transactionId', 'functionId', 'request'],
  additionalProperties: false,
  properties: {
    transactionId: { type: 'string', minLength: 1, maxLength: 128 },
    operationId: { type: 'string', minLength: 1, maxLength: 128 },
    functionId: { type: 'string', minLength: 3, maxLength: 128 },
    request: { type: 'object' },
    expectedRevision: { type: 'string' },
  },
};

export const XLSX_TRANSACTION_ID_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxTransactionIdRequest',
  required: ['transactionId'],
  additionalProperties: false,
  properties: { transactionId: { type: 'string', minLength: 1, maxLength: 128 } },
};

export const XLSX_TRANSACTION_STATUS_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxTransactionStatusRequest',
  additionalProperties: false,
  properties: { transactionId: { type: 'string', minLength: 1, maxLength: 128 } },
};

export const XLSX_BATCH_EXECUTE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'XlsxBatchExecuteRequest',
  required: ['operations'],
  additionalProperties: false,
  properties: {
    batchId: { type: 'string', minLength: 1, maxLength: 128 },
    operations: { type: 'array', minItems: 1, maxItems: 1000, items: BATCH_OPERATION_SCHEMA },
    atomicity: { type: 'string', enum: ['all-or-nothing', 'best-effort'] },
    conflictScope: { type: 'string', enum: ['object', 'part'] },
  },
};

/* ── 출력 스키마 ─────────────────────────────────────────────────────── */

/**
 * 시트 목록 항목 — R1.0 동결 엔진 출력 `{ sheet, index }`와 같은 모양이다.
 * (`xlsx.sheet.list` XC-05·R1.0 `packages/xlsx/test/session.test.ts`; `list/add/rename/remove` 공통)
 */
const SHEET_LIST_ENTRY: JsonSchema = {
  type: 'object',
  title: 'SheetListEntry',
  required: ['sheet', 'index'],
  properties: {
    sheet: { type: 'string' },
    index: { type: 'integer', minimum: 0 },
  },
};
const SHEETS_ARRAY: JsonSchema = { type: 'array', items: SHEET_LIST_ENTRY };
const MERGES_ARRAY: JsonSchema = { type: 'array', items: { type: 'string' } };

const RANGE_VIEW_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'RangeView',
  required: ['sheet', 'address', 'rows'],
  properties: {
    sheet: { type: 'string' },
    address: { type: 'string' },
    rows: { type: 'array', items: { type: 'array', items: CELL_VALUE } },
    // R1.3 FINAL additive — 읽기 전용 그리기 앵커(세부 모양은 contracts SheetDrawingAnchorView).
    drawings: { type: 'array', items: { type: 'object' } },
  },
};

const CELL_REF_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'CellRef',
  required: ['sheet', 'address'],
  properties: { sheet: { type: 'string' }, address: { type: 'string' } },
};

const RANGE_SET_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeSetValue',
  required: ['sheet', 'range', 'rows', 'cols', 'cells', 'skipped'],
  properties: {
    sheet: { type: 'string' },
    range: { type: 'string' },
    rows: { type: 'integer', minimum: 0 },
    cols: { type: 'integer', minimum: 0 },
    cells: { type: 'integer', minimum: 0 },
    skipped: { type: 'integer', minimum: 0 },
  },
};

const RANGE_CLEAR_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeClearValue',
  required: ['sheet', 'range', 'cells', 'skipped'],
  properties: {
    sheet: { type: 'string' },
    range: { type: 'string' },
    cells: { type: 'integer', minimum: 0 },
    skipped: { type: 'integer', minimum: 0 },
  },
};

const RANGE_STYLE_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeStyleValue',
  required: ['sheet', 'range', 'cells', 'skipped'],
  properties: {
    sheet: { type: 'string' },
    range: { type: 'string' },
    cells: { type: 'integer', minimum: 0 },
    skipped: { type: 'integer', minimum: 0 },
  },
};

const RANGE_MERGE_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeMergeValue',
  required: ['sheet', 'range', 'merges'],
  properties: { sheet: { type: 'string' }, range: { type: 'string' }, merges: MERGES_ARRAY },
};

const RANGE_UNMERGE_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxRangeUnmergeValue',
  required: ['sheet', 'range', 'removed', 'merges'],
  properties: {
    sheet: { type: 'string' },
    range: { type: 'string' },
    removed: MERGES_ARRAY,
    merges: MERGES_ARRAY,
  },
};

const SHEET_ADD_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetAddValue',
  required: ['sheet', 'index', 'sheets'],
  properties: {
    sheet: { type: 'string' },
    index: { type: 'integer', minimum: 0 },
    sheets: SHEETS_ARRAY,
  },
};

const SHEET_RENAME_REWRITTEN_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetRenameRewritten',
  required: ['formulaCells', 'definedNames', 'charts', 'conditionalAndValidation', 'hyperlinks', 'total', 'parts', 'skippedExternal', 'outOfScope'],
  properties: {
    formulaCells: { type: 'integer', minimum: 0 },
    definedNames: { type: 'integer', minimum: 0 },
    charts: { type: 'integer', minimum: 0 },
    conditionalAndValidation: { type: 'integer', minimum: 0 },
    hyperlinks: { type: 'integer', minimum: 0 },
    total: { type: 'integer', minimum: 0 },
    parts: { type: 'array', items: { type: 'string' } },
    skippedExternal: { type: 'integer', minimum: 0 },
    outOfScope: {
      type: 'object',
      required: ['total', 'parts', 'kinds'],
      properties: {
        total: { type: 'integer', minimum: 0 },
        parts: { type: 'array', items: { type: 'string' } },
        kinds: { type: 'array', items: { type: 'string' } },
      },
    },
  },
};

const SHEET_RENAME_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetRenameValue',
  required: ['from', 'sheet', 'sheets'],
  properties: {
    from: { type: 'string' },
    sheet: { type: 'string' },
    sheets: SHEETS_ARRAY,
    rewritten: SHEET_RENAME_REWRITTEN_OUTPUT,
  },
};

const STRUCTURE_SHIFT_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxStructureShiftValue',
  required: ['sheet', 'kind', 'op', 'at', 'count', 'movedCells', 'formulaCells', 'merges', 'changedParts'],
  properties: {
    sheet: { type: 'string' },
    kind: { type: 'string', enum: ['rows', 'cols'] },
    op: { type: 'string', enum: ['insert', 'delete'] },
    at: { type: 'integer', minimum: 1 },
    count: { type: 'integer', minimum: 1 },
    movedCells: { type: 'integer', minimum: 0 },
    formulaCells: { type: 'integer', minimum: 0 },
    merges: { type: 'integer', minimum: 0 },
    changedParts: { type: 'array', items: { type: 'string' } },
    removedCells: { type: 'integer', minimum: 0 },
  },
};

const STYLES_COMPACT_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxStylesCompactValue',
  required: ['before', 'after', 'removed', 'kept', 'remappedCells', 'remappedParts', 'changedParts'],
  properties: {
    before: { type: 'integer', minimum: 0 },
    after: { type: 'integer', minimum: 0 },
    removed: { type: 'integer', minimum: 0 },
    kept: { type: 'integer', minimum: 0 },
    remappedCells: { type: 'integer', minimum: 0 },
    remappedParts: { type: 'array', items: { type: 'string' } },
    changedParts: { type: 'array', items: { type: 'string' } },
  },
};

const SHEET_REMOVE_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxSheetRemoveValue',
  required: ['removed', 'sheets'],
  properties: { removed: { type: 'string' }, sheets: SHEETS_ARRAY },
};

const HISTORY_STATE_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'HistoryState',
  required: ['canUndo', 'canRedo', 'undoDepth', 'redoDepth', 'revision'],
  properties: {
    canUndo: { type: 'boolean' },
    canRedo: { type: 'boolean' },
    undoDepth: { type: 'integer', minimum: 0 },
    redoDepth: { type: 'integer', minimum: 0 },
    revision: { type: 'string' },
    undoLabel: { type: 'string' },
    redoLabel: { type: 'string' },
  },
};

const UNDO_REDO_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'UndoRedoResult',
  required: ['ok', 'direction', 'revisionBefore', 'revisionAfter', 'changedParts', 'history'],
  properties: {
    ok: { type: 'boolean' },
    direction: { type: 'string', enum: ['undo', 'redo'] },
    revisionBefore: { type: 'string' },
    revisionAfter: { type: 'string' },
    changedParts: { type: 'array', items: { type: 'string' } },
    history: HISTORY_STATE_OUTPUT,
    label: { type: 'string' },
    functionId: { type: 'string' },
    targetRef: { type: 'string' },
    error: { type: 'object', additionalProperties: true },
  },
};

const TRANSACTION_STATUS_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'TransactionStatus',
  required: ['transactionId', 'state', 'baseRevision', 'currentRevision', 'stagedCount', 'failedCount', 'changedParts'],
  properties: {
    transactionId: { type: 'string' },
    state: { type: 'string', enum: ['open', 'committed', 'aborted'] },
    baseRevision: { type: 'string' },
    currentRevision: { type: 'string' },
    staged: { type: 'array' },
    stagedCount: { type: 'integer', minimum: 0 },
    failedCount: { type: 'integer', minimum: 0 },
    changedParts: { type: 'array', items: { type: 'string' } },
  },
};

const TRANSACTION_COMMIT_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'TransactionCommitResult',
  required: ['ok', 'transactionId', 'state', 'revisionBefore', 'revisionAfter', 'changedParts', 'operations', 'failedOperations', 'undoPointCreated'],
  properties: {
    ok: { type: 'boolean' },
    transactionId: { type: 'string' },
    state: { type: 'string', enum: ['open', 'committed', 'aborted'] },
    revisionBefore: { type: 'string' },
    revisionAfter: { type: 'string' },
    changedParts: { type: 'array', items: { type: 'string' } },
    operations: { type: 'integer', minimum: 0 },
    failedOperations: { type: 'integer', minimum: 0 },
    undoPointCreated: { type: 'boolean' },
  },
};

/** `xlsx.transaction.status` 출력 — 단일 트랜잭션 또는 열린 트랜잭션 목록(oneOf로 단일 계약 고정). */
const TRANSACTION_STATUS_UNION_OUTPUT: JsonSchema = {
  oneOf: [
    TRANSACTION_STATUS_OUTPUT,
    {
      type: 'object',
      title: 'TransactionStatusList',
      required: ['transactions'],
      properties: { transactions: { type: 'array', items: TRANSACTION_STATUS_OUTPUT } },
    },
  ],
};

const EXECUTION_RESULT_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'ExecutionResultEnvelope',
  additionalProperties: true,
};

const BATCH_RESULT_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'BatchResult',
  additionalProperties: true,
};

const IMAGE_REPLACE_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxImageReplaceValue',
  required: ['partName', 'bytesBefore', 'bytesAfter', 'mimeType'],
  properties: {
    partName: { type: 'string' },
    bytesBefore: { type: 'integer', minimum: 0 },
    bytesAfter: { type: 'integer', minimum: 0 },
    mimeType: { type: 'string' },
  },
};

const IMAGE_INSERT_OUTPUT: JsonSchema = {
  type: 'object',
  title: 'XlsxImageInsertValue',
  required: ['sheet', 'partName', 'drawingPartName', 'mimeType', 'bytesAfter'],
  properties: {
    sheet: { type: 'string' },
    partName: { type: 'string' },
    drawingPartName: { type: 'string' },
    mimeType: { type: 'string' },
    bytesAfter: { type: 'integer', minimum: 0 },
  },
};

/* ── 카탈로그 ────────────────────────────────────────────────────────── */

const NAMESPACE = 'pkpilot.core.xlsx';

function entry(
  functionId: string,
  ko: string,
  en: string,
  inputSchemaId: string,
  outputSchemaId: string,
  evidence: string[],
  options: { preservation?: 'byte-preserving' | 'part-preserving' | 'semantic'; creates?: boolean } = {},
): FunctionRegistryEntry {
  return {
    identity: { functionId, version: '1.0.0', namespace: NAMESPACE, displayName: { ko, en } },
    documentFormats: ['xlsx'],
    inputSchemaId,
    outputSchemaId,
    errorCodes: [...XLSX_ERROR_CODES],
    preservation: options.preservation ?? 'part-preserving',
    creates: options.creates ?? false,
    evidence,
  };
}

const EXISTING_EVIDENCE = ['packages/xlsx/test/session.test.ts'];
const R11_EVIDENCE = ['packages/xlsx/test/r11-xlsx.test.ts'];
const R12_EVIDENCE = ['packages/xlsx/test/r12-xlsx-rewrite.test.ts', 'packages/xlsx/test/r12-styles-compact.test.ts'];
const R13_EVIDENCE = ['packages/xlsx/test/r13-structure-shift.test.ts'];

const out = (schemaId: string): string => schemaId.replace('/input@1', '/output@1');

/** XLSX 20함수 카탈로그 — 기존 3 + 신규 17(합계 20, 전체 103). */
export const XLSX_FUNCTIONS: FunctionRegistryEntry[] = [
  entry('xlsx.sheet.list', '시트 목록', 'List sheets', 'xlsx.sheet.list/input@1', out('xlsx.sheet.list/input@1'), EXISTING_EVIDENCE),
  entry('xlsx.sheet.read', '시트 읽기', 'Read sheet range', 'xlsx.sheet.read/input@1', out('xlsx.sheet.read/input@1'), EXISTING_EVIDENCE),
  entry('xlsx.cell.set', '셀 값 설정', 'Set cell value', 'xlsx.cell.set/input@1', out('xlsx.cell.set/input@1'), EXISTING_EVIDENCE),
  entry('xlsx.range.set', '범위 값 설정', 'Set range values', 'xlsx.range.set/input@1', out('xlsx.range.set/input@1'), R11_EVIDENCE),
  entry('xlsx.range.clear', '범위 지우기', 'Clear range', 'xlsx.range.clear/input@1', out('xlsx.range.clear/input@1'), R11_EVIDENCE),
  entry('xlsx.range.style', '범위 서식 설정', 'Set range style', 'xlsx.range.style/input@1', out('xlsx.range.style/input@1'), R11_EVIDENCE),
  entry('xlsx.range.merge', '셀 병합', 'Merge range', 'xlsx.range.merge/input@1', out('xlsx.range.merge/input@1'), R11_EVIDENCE),
  entry('xlsx.range.unmerge', '병합 해제', 'Unmerge range', 'xlsx.range.unmerge/input@1', out('xlsx.range.unmerge/input@1'), R11_EVIDENCE),
  entry('xlsx.sheet.add', '시트 추가', 'Add sheet', 'xlsx.sheet.add/input@1', out('xlsx.sheet.add/input@1'), R11_EVIDENCE),
  entry('xlsx.sheet.rename', '시트 이름 변경', 'Rename sheet', 'xlsx.sheet.rename/input@1', out('xlsx.sheet.rename/input@1'), R11_EVIDENCE),
  entry('xlsx.sheet.remove', '시트 삭제', 'Remove sheet', 'xlsx.sheet.remove/input@1', out('xlsx.sheet.remove/input@1'), R11_EVIDENCE),
  entry('xlsx.history.undo', '되돌리기', 'Undo', 'xlsx.history.undo/input@1', out('xlsx.history.undo/input@1'), R11_EVIDENCE),
  entry('xlsx.history.redo', '다시하기', 'Redo', 'xlsx.history.redo/input@1', out('xlsx.history.redo/input@1'), R11_EVIDENCE),
  entry('xlsx.history.state', '히스토리 상태', 'History state', 'xlsx.history.state/input@1', out('xlsx.history.state/input@1'), R11_EVIDENCE),
  entry('xlsx.transaction.begin', '트랜잭션 시작', 'Begin transaction', 'xlsx.transaction.begin/input@1', out('xlsx.transaction.begin/input@1'), R11_EVIDENCE),
  entry('xlsx.transaction.apply', '트랜잭션 적용', 'Apply within transaction', 'xlsx.transaction.apply/input@1', out('xlsx.transaction.apply/input@1'), R11_EVIDENCE),
  entry('xlsx.transaction.commit', '트랜잭션 커밋', 'Commit transaction', 'xlsx.transaction.commit/input@1', out('xlsx.transaction.commit/input@1'), R11_EVIDENCE),
  entry('xlsx.transaction.abort', '트랜잭션 중단', 'Abort transaction', 'xlsx.transaction.abort/input@1', out('xlsx.transaction.abort/input@1'), R11_EVIDENCE),
  entry('xlsx.transaction.status', '트랜잭션 상태', 'Transaction status', 'xlsx.transaction.status/input@1', out('xlsx.transaction.status/input@1'), R11_EVIDENCE),
  entry('xlsx.batch.execute', '배치 실행', 'Execute a batch', 'xlsx.batch.execute/input@1', out('xlsx.batch.execute/input@1'), R11_EVIDENCE),
  entry('xlsx.styles.compact', '스타일 시트 정리', 'Compact unused cell styles', 'xlsx.styles.compact/input@1', out('xlsx.styles.compact/input@1'), R12_EVIDENCE),
  entry('xlsx.rows.insert', '행 삽입', 'Insert rows', 'xlsx.rows.insert/input@1', out('xlsx.rows.insert/input@1'), R13_EVIDENCE),
  entry('xlsx.rows.delete', '행 삭제', 'Delete rows', 'xlsx.rows.delete/input@1', out('xlsx.rows.delete/input@1'), R13_EVIDENCE),
  entry('xlsx.cols.insert', '열 삽입', 'Insert columns', 'xlsx.cols.insert/input@1', out('xlsx.cols.insert/input@1'), R13_EVIDENCE),
  entry('xlsx.cols.delete', '열 삭제', 'Delete columns', 'xlsx.cols.delete/input@1', out('xlsx.cols.delete/input@1'), R13_EVIDENCE),
  entry('xlsx.image.replace', '그림 데이터 교체', 'Replace image data', 'xlsx.image.replace/input@1', out('xlsx.image.replace/input@1'), R13_EVIDENCE),
  entry('xlsx.image.insert', '시트 그림 삽입', 'Insert sheet image', 'xlsx.image.insert/input@1', out('xlsx.image.insert/input@1'), R13_EVIDENCE),
];

/** 20함수 입력 스키마 레지스트리 — `buildFormatManifest`의 `inputSchemas`에 그대로 넘긴다. */
export const XLSX_INPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = {
  'xlsx.sheet.list/input@1': XLSX_SHEET_LIST_INPUT_SCHEMA,
  'xlsx.sheet.read/input@1': XLSX_SHEET_READ_INPUT_SCHEMA,
  'xlsx.cell.set/input@1': XLSX_CELL_SET_INPUT_SCHEMA,
  'xlsx.range.set/input@1': XLSX_RANGE_SET_INPUT_SCHEMA,
  'xlsx.range.clear/input@1': XLSX_RANGE_CLEAR_INPUT_SCHEMA,
  'xlsx.range.style/input@1': XLSX_RANGE_STYLE_INPUT_SCHEMA,
  'xlsx.range.merge/input@1': XLSX_RANGE_MERGE_INPUT_SCHEMA,
  'xlsx.range.unmerge/input@1': XLSX_RANGE_UNMERGE_INPUT_SCHEMA,
  'xlsx.sheet.add/input@1': XLSX_SHEET_ADD_INPUT_SCHEMA,
  'xlsx.sheet.rename/input@1': XLSX_SHEET_RENAME_INPUT_SCHEMA,
  'xlsx.sheet.remove/input@1': XLSX_SHEET_REMOVE_INPUT_SCHEMA,
  'xlsx.history.undo/input@1': XLSX_EMPTY_INPUT_SCHEMA,
  'xlsx.history.redo/input@1': XLSX_EMPTY_INPUT_SCHEMA,
  'xlsx.history.state/input@1': XLSX_EMPTY_INPUT_SCHEMA,
  'xlsx.transaction.begin/input@1': XLSX_EMPTY_INPUT_SCHEMA,
  'xlsx.transaction.apply/input@1': XLSX_TRANSACTION_APPLY_INPUT_SCHEMA,
  'xlsx.transaction.commit/input@1': XLSX_TRANSACTION_ID_INPUT_SCHEMA,
  'xlsx.transaction.abort/input@1': XLSX_TRANSACTION_ID_INPUT_SCHEMA,
  'xlsx.transaction.status/input@1': XLSX_TRANSACTION_STATUS_INPUT_SCHEMA,
  'xlsx.batch.execute/input@1': XLSX_BATCH_EXECUTE_INPUT_SCHEMA,
  'xlsx.styles.compact/input@1': XLSX_STYLES_COMPACT_INPUT_SCHEMA,
  'xlsx.rows.insert/input@1': XLSX_ROWS_INSERT_INPUT_SCHEMA,
  'xlsx.rows.delete/input@1': XLSX_ROWS_DELETE_INPUT_SCHEMA,
  'xlsx.cols.insert/input@1': XLSX_COLS_INSERT_INPUT_SCHEMA,
  'xlsx.cols.delete/input@1': XLSX_COLS_DELETE_INPUT_SCHEMA,
  'xlsx.image.replace/input@1': XLSX_IMAGE_REPLACE_INPUT_SCHEMA,
  'xlsx.image.insert/input@1': XLSX_IMAGE_INSERT_INPUT_SCHEMA,
};

/** 20함수 출력 스키마 레지스트리(값 스키마 — manifest가 `materialized: true`로 표시). */
export const XLSX_OUTPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = {
  'xlsx.sheet.list/output@1': {
    type: 'object',
    title: 'XlsxSheetListValue',
    required: ['sheets'],
    properties: { sheets: SHEETS_ARRAY },
  },
  'xlsx.sheet.read/output@1': RANGE_VIEW_OUTPUT,
  'xlsx.cell.set/output@1': CELL_REF_OUTPUT,
  'xlsx.range.set/output@1': RANGE_SET_OUTPUT,
  'xlsx.range.clear/output@1': RANGE_CLEAR_OUTPUT,
  'xlsx.range.style/output@1': RANGE_STYLE_OUTPUT,
  'xlsx.range.merge/output@1': RANGE_MERGE_OUTPUT,
  'xlsx.range.unmerge/output@1': RANGE_UNMERGE_OUTPUT,
  'xlsx.sheet.add/output@1': SHEET_ADD_OUTPUT,
  'xlsx.sheet.rename/output@1': SHEET_RENAME_OUTPUT,
  'xlsx.sheet.remove/output@1': SHEET_REMOVE_OUTPUT,
  'xlsx.history.undo/output@1': UNDO_REDO_OUTPUT,
  'xlsx.history.redo/output@1': UNDO_REDO_OUTPUT,
  'xlsx.history.state/output@1': HISTORY_STATE_OUTPUT,
  'xlsx.transaction.begin/output@1': TRANSACTION_STATUS_OUTPUT,
  'xlsx.transaction.apply/output@1': EXECUTION_RESULT_OUTPUT,
  'xlsx.transaction.commit/output@1': TRANSACTION_COMMIT_OUTPUT,
  'xlsx.transaction.abort/output@1': TRANSACTION_COMMIT_OUTPUT,
  'xlsx.transaction.status/output@1': TRANSACTION_STATUS_UNION_OUTPUT,
  'xlsx.batch.execute/output@1': BATCH_RESULT_OUTPUT,
  'xlsx.styles.compact/output@1': STYLES_COMPACT_OUTPUT,
  'xlsx.rows.insert/output@1': STRUCTURE_SHIFT_OUTPUT,
  'xlsx.rows.delete/output@1': STRUCTURE_SHIFT_OUTPUT,
  'xlsx.cols.insert/output@1': STRUCTURE_SHIFT_OUTPUT,
  'xlsx.cols.delete/output@1': STRUCTURE_SHIFT_OUTPUT,
  'xlsx.image.replace/output@1': IMAGE_REPLACE_OUTPUT,
  'xlsx.image.insert/output@1': IMAGE_INSERT_OUTPUT,
};

/** 카탈로그에서 파생한 XLSX 함수 ID 목록(20개). */
export const XLSX_CATALOG_FUNCTION_IDS: readonly string[] = XLSX_FUNCTIONS.map((value) => value.identity.functionId);
