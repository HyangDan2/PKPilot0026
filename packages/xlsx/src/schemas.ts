/**
 * XLSX 함수 입출력 스키마 · 카탈로그 — Contract v1.1.0 R1.1 (Pickle B 구현).
 *
 * **정본은 `@pkpilot0026/contracts`** 다(A 소유, Contract v1.1.0 `XLSX_FUNCTIONS` 20개 ·
 * `XLSX_INPUT_SCHEMAS` · `XLSX_OUTPUT_SCHEMAS`). R1.1 통합에서 이 파일은 정본 스키마를
 * 그대로 가져와 **실행용 `InputSchema` 래퍼**(schemaId·validationMode·maxPayloadBytes)만
 * 입힌다. 그래서 카탈로그·manifest·실행 검증이 세 곳으로 갈라지지 않는다:
 *
 *  - `XLSX_FUNCTIONS`(20) / `XLSX_INPUT_SCHEMAS` / `XLSX_OUTPUT_SCHEMAS` — contracts 정본 재노출
 *  - `*_INPUT_SCHEMA` — 정본 JSON Schema + B 실행 메타데이터(요청 크기 한도 등)
 *  - `XLSX_MANIFEST` / `validateXlsxManifest()` — `@pkpilot0026/core` 정본 재노출(`manifest.ts`)
 *
 * `XLSX_FUNCTION_IDS`: 계약 v1.0.0(R1.0 동결) 동안에는 R1.0 3함수만 노출한다(R1.0 Gate A6·
 * Capability Matrix 기대값 무회귀). `CONTRACT_VERSION`이 `'1.1.0'`이면 카탈로그 20함수 전체다.
 */
import {
  CONTRACT_VERSION,
  XLSX_FUNCTIONS as CONTRACT_XLSX_FUNCTIONS,
  XLSX_INPUT_SCHEMAS as CONTRACT_XLSX_INPUT_SCHEMAS,
  XLSX_OUTPUT_SCHEMAS as CONTRACT_XLSX_OUTPUT_SCHEMAS,
  XLSX_CATALOG_FUNCTION_IDS as CONTRACT_XLSX_CATALOG_FUNCTION_IDS,
  type FunctionRegistryEntry,
  type InputSchema,
  type JsonSchema,
} from '@pkpilot0026/contracts';

/** 정본 카탈로그(20함수) — `@pkpilot0026/contracts` 단일 출처. */
export const XLSX_FUNCTIONS: FunctionRegistryEntry[] = CONTRACT_XLSX_FUNCTIONS;

/** 정본 입력 스키마 레지스트리(20함수) — `@pkpilot0026/contracts` 단일 출처. */
export const XLSX_INPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = CONTRACT_XLSX_INPUT_SCHEMAS;

/** 정본 출력 스키마 레지스트리(20함수) — `@pkpilot0026/contracts` 단일 출처. */
export const XLSX_OUTPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = CONTRACT_XLSX_OUTPUT_SCHEMAS;

/** 카탈로그에서 파생한 XLSX 함수 ID 목록(20개). */
export const XLSX_CATALOG_FUNCTION_IDS: readonly string[] = CONTRACT_XLSX_CATALOG_FUNCTION_IDS;

function canonicalInput(schemaId: string): JsonSchema {
  const schema = CONTRACT_XLSX_INPUT_SCHEMAS[schemaId];
  if (schema === undefined) throw new Error(`계약 정본에 XLSX 입력 스키마가 없다: ${schemaId}`);
  return schema;
}

function strictInput(schemaId: string, maxPayloadBytes?: number, transform?: (schema: JsonSchema) => JsonSchema): InputSchema {
  const schema = canonicalInput(schemaId);
  return {
    schemaId,
    validationMode: 'strict',
    ...(maxPayloadBytes === undefined ? {} : { maxPayloadBytes }),
    schema: transform === undefined ? schema : transform(schema),
  };
}

/**
 * 계약 타입 `CellValue`(태그드)와 contracts 정본 `CELL_VALUE.result` 스키마(원시 스칼라만 나열)
 * 의 불일치를 B 실행 경계에서 흡수한다 — 태그드 `{kind:'number', value:14}` 와 원시 `14` 를
 * 둘 다 스키마에 통과시키고, 엔진(`session.ts#fromOfficeValue`)도 두 모양을 모두 해석한다.
 * A 정본 스키마 수정 요청은 보고서에 기록.
 */
const TAGGED_CELL_RESULT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'CellValue',
  required: ['kind'],
  properties: {
    kind: { type: 'string', enum: ['empty', 'string', 'number', 'boolean', 'error', 'formula'] },
    value: { oneOf: [{ type: 'string' }, { type: 'number' }, { type: 'boolean' }] },
    formula: { type: 'string' },
  },
};

function acceptTaggedFormulaResult(schema: JsonSchema): JsonSchema {
  const patch = (node: unknown): unknown => {
    if (Array.isArray(node)) return node.map(patch);
    if (node === null || typeof node !== 'object') return node;
    const record = node as Record<string, unknown>;
    const out: Record<string, unknown> = {};
    for (const [key, value] of Object.entries(record)) {
      if (key === 'properties' && value !== null && typeof value === 'object' && !Array.isArray(value)) {
        const nextProps: Record<string, unknown> = {};
        for (const [propName, propSchema] of Object.entries(value as Record<string, unknown>)) {
          if (
            propName === 'result' &&
            propSchema !== null &&
            typeof propSchema === 'object' &&
            Array.isArray((propSchema as { oneOf?: unknown }).oneOf)
          ) {
            nextProps[propName] = {
              oneOf: [...((propSchema as { oneOf: unknown[] }).oneOf), TAGGED_CELL_RESULT_SCHEMA],
            };
          } else {
            nextProps[propName] = patch(propSchema);
          }
        }
        out[key] = nextProps;
      } else {
        out[key] = patch(value);
      }
    }
    return out;
  };
  return patch(schema) as JsonSchema;
}

/* ── 기존 v1.0.0 3함수 (정본 스키마 그대로) ───────────────────────── */

export const SET_CELL_INPUT_SCHEMA: InputSchema = strictInput('xlsx.cell.set/input@1', 64 * 1024);
export const READ_RANGE_INPUT_SCHEMA: InputSchema = strictInput('xlsx.sheet.read/input@1');
export const LIST_SHEETS_INPUT_SCHEMA: InputSchema = strictInput('xlsx.sheet.list/input@1');

/* ── 신규 v1.1.0 17함수 (정본 스키마 그대로) ──────────────────────── */

export const RANGE_SET_INPUT_SCHEMA: InputSchema = strictInput(
  'xlsx.range.set/input@1',
  1024 * 1024,
  acceptTaggedFormulaResult,
);
export const RANGE_CLEAR_INPUT_SCHEMA: InputSchema = strictInput('xlsx.range.clear/input@1');
export const RANGE_STYLE_INPUT_SCHEMA: InputSchema = strictInput('xlsx.range.style/input@1');
export const RANGE_MERGE_INPUT_SCHEMA: InputSchema = strictInput('xlsx.range.merge/input@1');
export const RANGE_UNMERGE_INPUT_SCHEMA: InputSchema = strictInput('xlsx.range.unmerge/input@1');
export const SHEET_ADD_INPUT_SCHEMA: InputSchema = strictInput('xlsx.sheet.add/input@1');
export const SHEET_RENAME_INPUT_SCHEMA: InputSchema = strictInput('xlsx.sheet.rename/input@1');
export const SHEET_REMOVE_INPUT_SCHEMA: InputSchema = strictInput('xlsx.sheet.remove/input@1');
export const HISTORY_UNDO_INPUT_SCHEMA: InputSchema = strictInput('xlsx.history.undo/input@1');
export const HISTORY_REDO_INPUT_SCHEMA: InputSchema = strictInput('xlsx.history.redo/input@1');
export const EMPTY_INPUT_SCHEMA: InputSchema = strictInput('xlsx.history.state/input@1');
export const TRANSACTION_BEGIN_INPUT_SCHEMA: InputSchema = strictInput('xlsx.transaction.begin/input@1');
export const TRANSACTION_APPLY_INPUT_SCHEMA: InputSchema = strictInput('xlsx.transaction.apply/input@1');
export const TRANSACTION_COMMIT_INPUT_SCHEMA: InputSchema = strictInput('xlsx.transaction.commit/input@1');
export const TRANSACTION_ABORT_INPUT_SCHEMA: InputSchema = strictInput('xlsx.transaction.abort/input@1');
export const TRANSACTION_STATUS_INPUT_SCHEMA: InputSchema = strictInput('xlsx.transaction.status/input@1');
export const BATCH_EXECUTE_INPUT_SCHEMA: InputSchema = strictInput('xlsx.batch.execute/input@1');

const R10_XLSX_FUNCTION_IDS = ['xlsx.sheet.list', 'xlsx.sheet.read', 'xlsx.cell.set'] as const;

/**
 * R1.0 Gate A6·Capability Matrix 기대값과의 무회귀 전환 게이트.
 * 계약 v1.0.0(R1.0 동결) 동안에는 R1.0 3함수만, A가 CONTRACT_VERSION을 1.1.0으로 올리면
 * 카탈로그 20함수 전체를 노출한다.
 */
export const XLSX_FUNCTION_IDS: readonly string[] =
  (CONTRACT_VERSION as string) === '1.0.0' ? [...R10_XLSX_FUNCTION_IDS] : XLSX_CATALOG_FUNCTION_IDS;
