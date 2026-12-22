/**
 * R1.1 A·B 정합 — XLSX 계약 스키마 ↔ 계약 타입 ↔ B 엔진 출력/입력의 단일 정본 검증.
 *
 *  - `CELL_VALUE.result`는 계약 타입 `CellValue`의 `formula.result?: CellValue`와 같은 태그드
 *    모양이다(원시 스칼라가 아니다). B 실행 경계의 임시 스키마 변형 없이 정본 스키마를 그대로 쓴다.
 *  - `xlsx.sheet.list/add/rename/remove` 출력의 `sheets`는 R1.0 동결 엔진 출력 `{ sheet, index }[]`다.
 *  - `FunctionIdentity.version`·`meta.functionVersion`은 함수 자체 버전(`1.0.0`)이고,
 *    `CONTRACT_VERSION`(`1.1.0`)과 독립이다(ENGINE_API.md 버전 표기 규칙).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  CONTRACT_VERSION,
  XLSX_FUNCTIONS,
  XLSX_INPUT_SCHEMAS,
  XLSX_OUTPUT_SCHEMAS,
  type JsonSchema,
} from '@pkpilot0026/contracts';
import { validateSchema } from '@pkpilot0026/core';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';

import { RANGE_SET_INPUT_SCHEMA } from '../../packages/xlsx/src/schemas.js';

const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../fixtures/xlsx/${name}`, import.meta.url))));

const schemaOf = (registry: Readonly<Record<string, JsonSchema>>, id: string): JsonSchema => {
  const schema = registry[id];
  if (schema === undefined) throw new Error(`스키마가 없다: ${id}`);
  return schema;
};

describe('XLSX 계약 스키마 정합 — CELL_VALUE ↔ CellValue 타입', () => {
  const rangeSet = schemaOf(XLSX_INPUT_SCHEMAS, 'xlsx.range.set/input@1');

  it('formula.result는 태그드 CellValue를 받는다(계약 타입과 같은 모양)', () => {
    const request = {
      sheet: '요약',
      range: 'A2:B2',
      values: [
        [
          { kind: 'string', value: '값' },
          { kind: 'formula', formula: '=B2*2', result: { kind: 'number', value: 14 } },
        ],
      ],
    };
    expect(validateSchema(request, rangeSet)).toEqual({ ok: true, violations: [] });

    // 스칼라·중첩 수식 결과도 태그드 CellValue면 통과한다.
    const nested = {
      sheet: '요약',
      range: 'A2',
      values: [[{ kind: 'formula', formula: '=1+1', result: { kind: 'formula', formula: '=2', result: { kind: 'number', value: 2 } } }]],
    };
    expect(validateSchema(nested, rangeSet).ok).toBe(true);
  });

  it('원시 스칼라 result는 계약 타입 위반이므로 스키마가 거부한다', () => {
    const rawScalar = {
      sheet: '요약',
      range: 'A2',
      values: [[{ kind: 'formula', formula: '=B2*2', result: 14 }]],
    };
    expect(validateSchema(rawScalar, rangeSet).ok).toBe(false);
    const rawNull = { sheet: '요약', range: 'A2', values: [[{ kind: 'formula', formula: '=B2*2', result: null }]] };
    expect(validateSchema(rawNull, rangeSet).ok).toBe(false);
  });

  it('B 실행 경계 스키마는 정본 계약 스키마를 변형 없이 그대로 쓴다', () => {
    expect(RANGE_SET_INPUT_SCHEMA.schema).toEqual(rangeSet);
    expect(RANGE_SET_INPUT_SCHEMA.schemaId).toBe('xlsx.range.set/input@1');
  });

  it('엔진 셀 쓰기·읽기 출력이 정본 스키마로 검증된다(태그드 결과 포함)', async () => {
    const doc = XlsxDocument.open(fixture('browser-workbook.xlsx'), { documentId: 'align-cellvalue' });
    const set = await doc.execute({
      functionId: 'xlsx.range.set',
      request: {
        sheet: '요약',
        range: 'C2',
        values: [[{ kind: 'formula', formula: '=1+1', result: { kind: 'number', value: 2 } }]],
      },
    });
    expect(set.ok).toBe(true);

    const read = await doc.execute({
      functionId: 'xlsx.sheet.read',
      request: { sheet: '요약' },
    });
    expect(read.ok).toBe(true);
    if (!read.ok) return;
    const readSchema = schemaOf(XLSX_OUTPUT_SCHEMAS, 'xlsx.sheet.read/output@1');
    expect(validateSchema(read.value, readSchema)).toEqual({ ok: true, violations: [] });
    const rows = (read.value as { rows: unknown[][] }).rows;
    expect(rows.some((row) => row.some((cell) => (cell as { kind?: string }).kind === 'formula'))).toBe(true);

    // 원시 스칼라 결과를 보내면 커널 입력 검증이 INVALID_REQUEST로 거부한다(문서 무변경).
    const before = doc.revision.revision;
    const rejected = await doc.execute({
      functionId: 'xlsx.range.set',
      request: { sheet: '요약', range: 'C2', values: [[{ kind: 'formula', formula: '=1+1', result: 2 }]] },
    });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) expect(rejected.error.code).toBe('INVALID_REQUEST');
    expect(doc.revision.revision).toBe(before);
  });
});

describe('XLSX 계약 스키마 정합 — xlsx.sheet.list/add/rename/remove output@1', () => {
  it('sheets 출력은 R1.0 동결 엔진 출력 { sheet, index }[]와 같은 모양이다', async () => {
    const doc = XlsxDocument.open(fixture('browser-workbook.xlsx'), { documentId: 'align-sheets' });

    const listed = await doc.execute({ functionId: 'xlsx.sheet.list', request: {} });
    expect(listed.ok).toBe(true);
    if (!listed.ok) return;
    expect(listed.value).toEqual({
      sheets: [
        { sheet: '요약', index: 0 },
        { sheet: '메모', index: 1 },
      ],
    });
    const listSchema = schemaOf(XLSX_OUTPUT_SCHEMAS, 'xlsx.sheet.list/output@1');
    expect(validateSchema(listed.value, listSchema)).toEqual({ ok: true, violations: [] });
    // R1.1 amending 초안의 string[] 모양은 실제 R1.0 엔진 출력과 달라 거부된다.
    expect(validateSchema({ sheets: ['요약', '메모'] }, listSchema).ok).toBe(false);

    const added = await doc.execute({ functionId: 'xlsx.sheet.add', request: { name: '셋째' } });
    expect(added.ok).toBe(true);
    if (added.ok) {
      const schema = schemaOf(XLSX_OUTPUT_SCHEMAS, 'xlsx.sheet.add/output@1');
      expect(validateSchema(added.value, schema)).toEqual({ ok: true, violations: [] });
      expect(added.value).toMatchObject({
        sheet: '셋째',
        index: 2,
        sheets: [
          { sheet: '요약', index: 0 },
          { sheet: '메모', index: 1 },
          { sheet: '셋째', index: 2 },
        ],
      });
    }

    const renamed = await doc.execute({ functionId: 'xlsx.sheet.rename', request: { sheet: '셋째', name: '셋째 이름' } });
    expect(renamed.ok).toBe(true);
    if (renamed.ok) {
      const schema = schemaOf(XLSX_OUTPUT_SCHEMAS, 'xlsx.sheet.rename/output@1');
      expect(validateSchema(renamed.value, schema)).toEqual({ ok: true, violations: [] });
      expect(renamed.value).toMatchObject({ from: '셋째', sheet: '셋째 이름' });
    }

    const removed = await doc.execute({ functionId: 'xlsx.sheet.remove', request: { sheet: '셋째 이름' } });
    expect(removed.ok).toBe(true);
    if (removed.ok) {
      const schema = schemaOf(XLSX_OUTPUT_SCHEMAS, 'xlsx.sheet.remove/output@1');
      expect(validateSchema(removed.value, schema)).toEqual({ ok: true, violations: [] });
      expect(removed.value).toMatchObject({ removed: '셋째 이름' });
    }
  });
});

describe('XLSX 버전 표기 정책 — functionVersion(1.0.0) ↔ CONTRACT_VERSION(1.1.0)', () => {
  it('카탈로그 20함수의 함수 버전은 1.0.0이고 계약 버전은 1.1.0이다', () => {
    expect(CONTRACT_VERSION).toBe('1.3.0');
    expect(XLSX_FUNCTIONS).toHaveLength(25);
    expect(XLSX_FUNCTIONS.every((entry) => entry.identity.version === '1.0.0')).toBe(true);
  });

  it('실행 메타 functionVersion은 계약 버전이 아니라 함수 자체 버전을 싣는다', async () => {
    const doc = XlsxDocument.open(fixture('browser-workbook.xlsx'), { documentId: 'align-version' });
    const read = await doc.execute({ functionId: 'xlsx.sheet.list', request: {} });
    expect(read.meta.functionVersion).toBe('1.0.0');
    expect(read.meta.functionVersion).not.toBe(CONTRACT_VERSION);
    const write = await doc.execute({
      functionId: 'xlsx.cell.set',
      request: { sheet: '요약', address: 'A2', value: { kind: 'string', value: '버전' } },
    });
    expect(write.meta.functionVersion).toBe('1.0.0');
  });
});
