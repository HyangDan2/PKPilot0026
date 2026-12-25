/**
 * 표에 여러 행을 한 번에 채우는 변경. 엔진 함수가 아니라 이 페이지가 엔진 함수들로 펼친다.
 *
 * 양식의 표는 대개 빈 행이 하나뿐이다. 칸마다 변경을 하나씩 적게 하면 모델은 없는 행에 쓰거나 목록을 깨뜨린다.
 */
import type { HostDocument } from '../lib/document-host';
import { docxTables } from './read';

export const FILL_ROWS = 'docx.table.fillRows';
const MAX_ROWS = 200;

export const FILL_ROWS_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['table', 'row', 'rows'],
  properties: {
    table: { type: 'integer', minimum: 0 },
    row: { type: 'integer', minimum: 0, description: '채우기 시작할 행.' },
    rows: {
      type: 'array', minItems: 1, maxItems: MAX_ROWS,
      items: { type: 'array', minItems: 1, items: { type: ['string', 'number'] } },
      description: '행마다 왼쪽 칸부터의 값. 빈 글자는 그 칸을 건드리지 않는다.',
    },
  },
} as const;

export class FillRowsError extends Error {}

export interface EngineOp {
  readonly functionId: string;
  readonly request: Record<string, unknown>;
}

const isIndex = (value: unknown): value is number => Number.isInteger(value) && (value as number) >= 0;

/** `row`부터 이어진 빈 행을 먼저 쓰고 모자란 만큼만 넣는다. 글자가 있는 행은 덮지 않고 아래로 민다. */
export async function expandFillRows(doc: HostDocument, request: unknown): Promise<EngineOp[]> {
  const { table, row, rows, ...rest } = (request ?? {}) as Record<string, unknown>;
  if (!isIndex(table) || !isIndex(row) || !Array.isArray(rows) || rows.length === 0 || rows.length > MAX_ROWS
    || Object.keys(rest).length > 0
    || !rows.every((cells) => Array.isArray(cells) && cells.every((cell) => typeof cell === 'string' || Number.isFinite(cell)))) {
    throw new FillRowsError('입력은 {table, row, rows}이고 rows는 [["칸","칸"],…] 모양이어야 합니다.');
  }
  const { tables, texts } = await docxTables(doc);
  const view = tables.find((entry) => entry.index === table);
  if (view === undefined) throw new FillRowsError(`표 ${table}이 없습니다. 표는 ${tables.length}개입니다.`);
  if (row > view.rows) throw new FillRowsError(`표 ${table}은 ${view.rows}행입니다. row는 0~${view.rows}이어야 합니다.`);
  const widest = Math.max(...(rows as unknown[][]).map((cells) => cells.length));
  if (widest > view.cols) throw new FillRowsError(`표 ${table}은 ${view.cols}열인데 ${widest}칸을 적었습니다.`);

  const isBlank = (index: number): boolean =>
    index < view.rows
    && Array.from({ length: view.cols }, (_, col) => texts.get(`${table}:${index}:${col}`) ?? '').every((text) => text.trim() === '');
  let blank = 0;
  while (blank < rows.length && isBlank(row + blank)) blank += 1;

  if (blank < rows.length && row + blank === 0) throw new FillRowsError('첫 행 앞에는 행을 넣을 수 없습니다. row를 1 이상으로 하세요.');

  const ops: EngineOp[] = [];
  const templateRow = Math.min(row, view.rows - 1);
  for (let index = blank; index < rows.length; index += 1) {
    // 엔진의 at은 "그 행 뒤"다.
    ops.push({ functionId: 'docx.table.insertRow', request: { table, at: row + blank - 1, templateRow } });
  }
  (rows as (string | number)[][]).forEach((cells, r) => cells.forEach((cell, col) => {
    if (cell !== '') ops.push({ functionId: 'docx.table.setCellText', request: { table, row: row + r, col, text: String(cell) } });
  }));
  return ops;
}
