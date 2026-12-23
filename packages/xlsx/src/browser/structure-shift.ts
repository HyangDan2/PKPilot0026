/**
 * XLSX 행·열 삽입/삭제 — R1.3 Contract v1.3.0 (§0 Minimum Office / WO-R13-A).
 *
 * 모델(시트 rows·merges·columns)을 이동하고, 모든 시트의 수식 셀과 시트 한정 참조를
 * "시트 한정 `시트!A1` · 비한정(같은 시트) A1" 규칙으로 다시 쓴다.
 *
 * 수식 참조 변환 규칙(Excel과 같은 삽입/삭제 의미):
 *  - 삽입(행 at0, count n): 참조 행 r >= at0 → r + n. 범위는 시작·끝을 각각 같은 규칙으로 옮겨
 *    삽입 경계를 가로지르면 자연히 늘어난다(B1:B5, 3행 삽입 → B1:B6).
 *  - 삭제(행 at0..at0+n-1): 범위 밖은 유지, 뒤쪽은 n만큼 당김, 삭제 구간에 걸친 범위는
 *    잘라내고(끝이 삭제 구간이면 at0-1), 남는 행이 없으면 `#REF!`로 바꾼다.
 *  - `$` 절대 표시는 유지한다(엑셀도 삽입/삭제에서 절대 참조를 이동한다).
 *  - 문자열 리터럴("...")·따옴표 시트 이름('...')·함수 이름은 건드리지 않는다.
 *  - 다른 시트의 비한정 참조는 그 시트 기준이므로 변환하지 않는다.
 */
import { columnIndex, columnLabel } from '../address.js';
import type { Cell, CellValue, ColumnDefinition, Sheet, Workbook } from '../model.js';
import { isFormula } from '../model.js';

import { parseRange, rangeAddress, type CellRange } from './range.js';

export type ShiftAxis = 'rows' | 'cols';
export type ShiftOp = 'insert' | 'delete';

export type StructureShiftErrorCode =
  | 'invalid-at'
  | 'invalid-count'
  | 'unsupported-feature'
  | 'limit'
  | 'last-remaining';

export class StructureShiftError extends Error {
  readonly code: StructureShiftErrorCode;
  /** 계약 `error.details.reason`으로 노출할 세부 사유(선택). */
  readonly detailReason: string | undefined;
  /** 계약 `error.details.feature`로 노출할 기능 식별자(선택). */
  readonly feature: string | undefined;
  constructor(code: StructureShiftErrorCode, message: string, detailReason?: string, feature?: string) {
    super(message);
    this.name = 'StructureShiftError';
    this.code = code;
    this.detailReason = detailReason;
    this.feature = feature;
  }
}

const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;

interface AxisMapper {
  /** 시작 좌표 매핑(삭제 구간 안이면 at0로 클램프). */
  start(value: number): number;
  /** 끝 좌표 매핑(삭제 구간 안이면 at0-1로 클램프). */
  end(value: number): number;
  /** 단일 셀 좌표 매핑(삭제 구간이면 null → #REF!). */
  point(value: number): number | null;
}

function makeMapper(op: ShiftOp, at0: number, count: number): AxisMapper {
  if (op === 'insert') {
    return {
      start: (value) => (value >= at0 ? value + count : value),
      end: (value) => (value >= at0 ? value + count : value),
      point: (value) => (value >= at0 ? value + count : value),
    };
  }
  const endDelete = at0 + count - 1;
  return {
    start: (value) => (value < at0 ? value : value > endDelete ? value - count : at0),
    end: (value) => (value < at0 ? value : value > endDelete ? value - count : at0 - 1),
    point: (value) => (value < at0 ? value : value > endDelete ? value - count : null),
  };
}

/**
 * 범위 하나를 이동한다. 남는 영역이 없으면 null(→ `#REF!`).
 * 삽입은 범위가 경계를 가로지르면 시작·끝 각각이 밀려 늘어난다.
 */
function mapRange(range: CellRange, axis: ShiftAxis, op: ShiftOp, at0: number, count: number): CellRange | null {
  const rowMap = axis === 'rows' ? makeMapper(op, at0, count) : null;
  const colMap = axis === 'cols' ? makeMapper(op, at0, count) : null;
  const fromRow = rowMap ? rowMap.start(range.from.row) : range.from.row;
  const toRow = rowMap ? rowMap.end(range.to.row) : range.to.row;
  const fromCol = colMap ? colMap.start(range.from.column) : range.from.column;
  const toCol = colMap ? colMap.end(range.to.column) : range.to.column;
  if (toRow < fromRow || toCol < fromCol) return null;
  return {
    from: { row: Math.min(fromRow, toRow), column: Math.min(fromCol, toCol) },
    to: { row: Math.max(fromRow, toRow), column: Math.max(fromCol, toCol) },
  };
}

function mapPoint(
  row: number,
  column: number,
  axis: ShiftAxis,
  op: ShiftOp,
  at0: number,
  count: number,
): { row: number; column: number } | null {
  const nextRow = axis === 'rows' ? makeMapper(op, at0, count).point(row) : row;
  const nextCol = axis === 'cols' ? makeMapper(op, at0, count).point(column) : column;
  if (nextRow === null || nextCol === null) return null;
  if (nextRow < 0 || nextCol < 0 || nextRow >= MAX_ROWS || nextCol >= MAX_COLS) return null;
  return { row: nextRow, column: nextCol };
}

// 시트 접두사 — 따옴표 시트명(공백·한글·이스케이프)과 비따옴표 시트명(유니코드 문자 허용).
const SHEET_PREFIX = /^(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{N}_. ]*))!/u;
// 3D 시트 참조(Sheet1:Sheet3!A1 등) — 안전하게 다시 쓸 수 없어 명시 거절한다.
const THREED_PREFIX = /^(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_. ]*):(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_. ]*)!/u;
// 시트 접두사 뒤의 본문 토큰(셀 범위·이름·구조화 접두사 등).
const SHEET_BODY = /^(?:'[^']*'|[A-Za-z0-9_.$]+)(?::(?:'[^']*'|[A-Za-z0-9_.$]+))?/;
const CELL_TOKEN = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})(?::(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6}))?/;
const COL_RANGE_TOKEN = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/;
const ROW_RANGE_TOKEN = /^(\$?)([1-9]\d{0,6}):(\$?)([1-9]\d{0,6})/;

const IDENT_CHAR = /[A-Za-z0-9_.$\p{L}\p{N}]/u;
const TOKEN_BOUNDARY_BLOCKER = /[A-Za-z0-9_.(\p{L}]/u;

function isTokenBoundary(text: string, index: number): boolean {
  if (index >= text.length) return true;
  const ch = text[index]!;
  return !TOKEN_BOUNDARY_BLOCKER.test(ch);
}

function unsupportedReference(kind: string, snippet: string): StructureShiftError {
  const clipped = snippet.length > 48 ? `${snippet.slice(0, 48)}…` : snippet;
  return new StructureShiftError(
    'unsupported-feature',
    `수식의 ${kind}를 안전하게 해석할 수 없어 행·열 이동으로 참조를 다시 쓸 수 없다: ${clipped}`,
    'unsupported-formula-reference',
  );
}

function parseCol(label: string): number | null {
  try {
    const index = columnIndex(label);
    return index >= 0 && index < MAX_COLS ? index : null;
  } catch {
    return null;
  }
}

export interface FormulaTransformOptions {
  /** 변환 대상 시트 이름(대소문자 무시). */
  readonly targetSheet: string;
  /** 수식이 들어 있는 셀의 시트 이름 — 비한정 참조가 이 시트를 뜻한다. */
  readonly contextSheet: string;
  readonly axis: ShiftAxis;
  readonly op: ShiftOp;
  /** 0-기반 삽입/삭제 시작 좌표. */
  readonly at0: number;
  readonly count: number;
}

/** 수식 하나(선행 `=` 없이 저장된 문자열)를 변환한다. 바뀌지 않으면 같은 문자열을 돌려준다. */
export function transformFormulaReferences(formula: string, options: FormulaTransformOptions): string {
  const { targetSheet, contextSheet, axis, op, at0, count } = options;
  const targetLower = targetSheet.toLowerCase();
  let out = '';
  let index = 0;
  let cursor = 0;

  const flush = (to: number) => {
    out += formula.slice(cursor, to);
    cursor = to;
  };

  const transformBody = (body: string, sheetMatches: boolean): string => {
    if (!sheetMatches) return body;
    // 열 범위 A:C
    const colRange = COL_RANGE_TOKEN.exec(body);
    if (colRange && isTokenBoundary(body, colRange[0].length) && body[colRange[0].length] !== ':') {
      const a = parseCol(colRange[2]!);
      const b = parseCol(colRange[4]!);
      if (a !== null && b !== null && axis === 'cols') {
        const lo = Math.min(a, b);
        const hi = Math.max(a, b);
        const mapped = mapRange(
          { from: { row: 0, column: lo }, to: { row: 0, column: hi } },
          'cols',
          op,
          at0,
          count,
        );
        if (!mapped) return '#REF!';
        const first = `${colRange[1]}${columnLabel(mapped.from.column)}`;
        const second = `${colRange[3]}${columnLabel(mapped.to.column)}`;
        return `${first}:${second}${body.slice(colRange[0].length)}`;
      }
      if (a !== null && b !== null) return body;
    }
    // 행 범위 1:5
    const rowRange = ROW_RANGE_TOKEN.exec(body);
    if (rowRange && isTokenBoundary(body, rowRange[0].length)) {
      const a = Number(rowRange[2]) - 1;
      const b = Number(rowRange[4]) - 1;
      if (axis === 'rows') {
        const mapped = mapRange(
          { from: { row: Math.min(a, b), column: 0 }, to: { row: Math.max(a, b), column: 0 } },
          'rows',
          op,
          at0,
          count,
        );
        if (!mapped) return '#REF!';
        return `${rowRange[1]}${mapped.from.row + 1}:${rowRange[3]}${mapped.to.row + 1}${body.slice(rowRange[0].length)}`;
      }
      return body;
    }
    // 셀·셀 범위 A1 / A1:B2
    const cell = CELL_TOKEN.exec(body);
    if (cell) {
      const consumed = cell[0].length;
      if (!isTokenBoundary(body, consumed)) return body;
      const startCol = parseCol(cell[2]!);
      const startRow = Number(cell[4]) - 1;
      if (startCol === null || startRow >= MAX_ROWS) return body;
      const tail = body.slice(consumed);
      if (cell[6] !== undefined && cell[8] !== undefined) {
        const endCol = parseCol(cell[6]);
        const endRow = Number(cell[8]) - 1;
        if (endCol === null || endRow >= MAX_ROWS) return body;
        const mapped = mapRange(
          {
            from: { row: Math.min(startRow, endRow), column: Math.min(startCol, endCol) },
            to: { row: Math.max(startRow, endRow), column: Math.max(startCol, endCol) },
          },
          axis,
          op,
          at0,
          count,
        );
        if (!mapped) return `#REF!${tail}`;
        const first = `${cell[1]}${columnLabel(mapped.from.column)}${cell[3]}${mapped.from.row + 1}`;
        const second = `${cell[5]}${columnLabel(mapped.to.column)}${cell[7]}${mapped.to.row + 1}`;
        return `${first}:${second}${tail}`;
      }
      const moved = mapPoint(startRow, startCol, axis, op, at0, count);
      if (!moved) return `#REF!${tail}`;
      return `${cell[1]}${columnLabel(moved.column)}${cell[3]}${moved.row + 1}${tail}`;
    }
    return body;
  };

  while (index < formula.length) {
    const ch = formula[index]!;
    // 문자열 리터럴 — 통째로 복사(이중 따옴표 이스케이프)
    if (ch === '"') {
      index += 1;
      while (index < formula.length) {
        if (formula[index] === '"') {
          if (formula[index + 1] === '"') {
            index += 2;
            continue;
          }
          index += 1;
          break;
        }
        index += 1;
      }
      continue;
    }
    // 시트 접두사 '...'! 또는 Name! (앞 문자가 식별자 문자면 함수·이름의 일부일 수 있다)
    const prev = index === 0 ? '' : formula[index - 1]!;
    const canStartPrefix = !IDENT_CHAR.test(prev);
    if (canStartPrefix && (ch === "'" || /[\p{L}_]/u.test(ch))) {
      const rest = formula.slice(index);
      // 3D 시트 참조(Sheet1:Sheet3!)는 안전하게 해석할 수 없다 → 명시 거절.
      if (THREED_PREFIX.test(rest)) throw unsupportedReference('3D 시트 참조', rest);
      const prefix = SHEET_PREFIX.exec(rest);
      if (prefix !== null) {
        const sheetName = prefix[1] !== undefined ? prefix[1].replace(/''/g, "'") : prefix[2]!;
        // 외부 통합 문서 참조([Book]Sheet!)와 따옴표 안 3D 참조도 안전하지 않다.
        if (/[\[\]]/.test(sheetName)) throw unsupportedReference('외부 통합 문서 참조', rest);
        if (sheetName.includes(':')) throw unsupportedReference('3D 시트 참조', rest);
        const after = index + prefix[0].length;
        const bodyMatch = SHEET_BODY.exec(formula.slice(after));
        if (bodyMatch === null) {
          index = after;
          continue;
        }
        const rawBody = bodyMatch[0];
        const bodyEnd = after + rawBody.length;
        // 뒤쪽 토큰 경계를 전체 수식 기준으로 확인한다(본문 조각만 보면 Data!LOG10(의 'LOG10'이 셀 주소가 된다).
        if (isTokenBoundary(formula, bodyEnd)) {
          const matches = sheetName.toLowerCase() === targetLower;
          const transformed = transformBody(rawBody, matches);
          if (transformed !== rawBody) {
            flush(after);
            out += transformed;
            cursor = bodyEnd;
            index = cursor;
            continue;
          }
        }
        index = bodyEnd;
        continue;
      }
      // 닫히지 않은 따옴표 시트명 등 해석할 수 없는 접두사.
      if (ch === "'") throw unsupportedReference('시트 참조', rest);
    }
    // 일반 참조 — 앞이 식별자 문자면 건너뛴다(함수 이름 등)
    if (canStartPrefix && /[\$A-Za-z0-9]/.test(ch)) {
      const rest = formula.slice(index);
      const sameSheet = contextSheet.toLowerCase() === targetLower;
      const match = CELL_TOKEN.exec(rest) ?? COL_RANGE_TOKEN.exec(rest) ?? ROW_RANGE_TOKEN.exec(rest);
      if (match) {
        const rawBody = match[0];
        const bodyEnd = index + rawBody.length;
        // 뒤쪽 토큰 경계를 전체 수식 기준으로 확인한다 — LOG10(A1)의 'LOG10', DEC2BIN(의 'DEC2', A1_NAME 등을 셀 주소로 오해하지 않는다.
        if (isTokenBoundary(formula, bodyEnd)) {
          const transformed = transformBody(rawBody, sameSheet);
          if (transformed !== rawBody) {
            flush(index);
            out += transformed;
            cursor = bodyEnd;
            index = cursor;
            continue;
          }
        }
        index = bodyEnd;
        continue;
      }
    }
    // 구조화 참조(표, Table1[Col])·외부 참조의 대괄호는 안전하게 해석할 수 없다.
    if (ch === '[' || ch === ']') throw unsupportedReference('구조화·외부 참조(대괄호)', formula.slice(index));
    // 시트 접두사로 소비되지 않은 '!' — 해석할 수 없는 시트 참조다.
    if (ch === '!') throw unsupportedReference('시트 참조', formula.slice(Math.max(0, index - 24), index + 24));
    index += 1;
  }
  flush(formula.length);
  return out === formula ? formula : out;
}

export interface ShiftStructureResult {
  readonly workbook: Workbook;
  readonly movedCells: number;
  readonly removedCells: number;
  readonly formulaCells: number;
  readonly merges: number;
}

function emptyRows(count: number): Cell[][] {
  const out: Cell[][] = [];
  for (let i = 0; i < count; i += 1) out.push([]);
  return out;
}

function shiftSheet(sheet: Sheet, axis: ShiftAxis, op: ShiftOp, at0: number, count: number): {
  sheet: Sheet;
  movedCells: number;
  removedCells: number;
  merges: number;
} {
  const rows: Cell[][] = sheet.rows.map((row) => [...row]);
  let movedCells = 0;
  let removedCells = 0;
  const countCells = (list: readonly (readonly Cell[])[]) =>
    list.reduce((sum, row) => sum + row.reduce((acc, cell) => acc + (cell.value !== null ? 1 : 0), 0), 0);

  let nextRows: Cell[][];
  if (axis === 'rows') {
    if (op === 'insert') {
      movedCells = countCells(rows.slice(at0));
      nextRows = [...rows.slice(0, at0), ...emptyRows(count), ...rows.slice(at0)];
    } else {
      removedCells = countCells(rows.slice(at0, at0 + count));
      movedCells = countCells(rows.slice(at0 + count));
      nextRows = [...rows.slice(0, at0), ...rows.slice(at0 + count)];
    }
  } else {
    if (op === 'insert') {
      nextRows = rows.map((row) => {
        if (row.length <= at0) return row;
        movedCells += row.slice(at0).reduce((acc, cell) => acc + (cell.value !== null ? 1 : 0), 0);
        return [...row.slice(0, at0), ...emptyRows(count).map(() => ({ value: null }) as Cell), ...row.slice(at0)];
      });
    } else {
      nextRows = rows.map((row) => {
        if (row.length <= at0) return row;
        removedCells += row.slice(at0, at0 + count).reduce((acc, cell) => acc + (cell.value !== null ? 1 : 0), 0);
        movedCells += row.slice(at0 + count).reduce((acc, cell) => acc + (cell.value !== null ? 1 : 0), 0);
        return [...row.slice(0, at0), ...row.slice(at0 + count)];
      });
    }
  }

  // 병합 범위 조정
  let mergesAdjusted = 0;
  const merges: string[] = [];
  let mergesChanged = false;
  for (const reference of sheet.merges ?? []) {
    let parsed: CellRange;
    try {
      parsed = parseRange(reference);
    } catch {
      merges.push(reference);
      continue;
    }
    const mapped = mapRange(parsed, axis, op, at0, count);
    if (mapped === null) {
      mergesChanged = true;
      mergesAdjusted += 1;
      continue;
    }
    const nextReference = rangeAddress(mapped);
    if (nextReference !== reference) {
      mergesChanged = true;
      mergesAdjusted += 1;
    }
    merges.push(nextReference);
  }

  // 열 정의(width/hidden) 이동
  let columns: ColumnDefinition[] | undefined = sheet.columns === undefined ? undefined : [...sheet.columns];
  if (columns !== undefined && axis === 'cols') {
    if (op === 'insert') {
      const filler: ColumnDefinition[] = [];
      for (let i = 0; i < count; i += 1) filler.push({});
      columns = [...columns.slice(0, at0), ...filler, ...columns.slice(at0)];
    } else {
      columns = [...columns.slice(0, at0), ...columns.slice(at0 + count)];
      if (columns.length === 0) columns = undefined;
    }
  }

  return {
    sheet: {
      ...sheet,
      rows: nextRows,
      ...(sheet.merges === undefined ? {} : mergesChanged ? { merges } : {}),
      ...(columns === undefined ? {} : { columns }),
      ...(sheet.columns !== undefined && columns === undefined ? { columns: undefined } : {}),
    },
    movedCells,
    removedCells,
    merges: mergesAdjusted,
  };
}

/** 워크북 전체에서 대상 시트의 행/열을 삽입·삭제한다(수식 참조 포함). */
export function shiftWorkbookStructure(
  workbook: Workbook,
  sheetName: string,
  axis: ShiftAxis,
  op: ShiftOp,
  at: number,
  count: number,
): ShiftStructureResult {
  if (!Number.isInteger(at) || at < 1) {
    throw new StructureShiftError('invalid-at', `at은 1 이상의 정수여야 한다: ${at}`);
  }
  if (!Number.isInteger(count) || count < 1 || count > 1000) {
    throw new StructureShiftError('invalid-count', `count는 1..1000 정수여야 한다: ${count}`);
  }
  const max = axis === 'rows' ? MAX_ROWS : MAX_COLS;
  if (at + count - 1 > max) {
    throw new StructureShiftError('limit', `${axis === 'rows' ? '행' : '열'} ${at}+${count - 1}이 최대 ${max}를 넘는다`);
  }
  const at0 = at - 1;
  const targetIndex = workbook.sheets.findIndex((sheet) => sheet.name === sheetName);
  if (targetIndex < 0) {
    throw new StructureShiftError('invalid-at', `시트가 없다: ${sheetName}`);
  }
  if (op === 'delete' && axis === 'rows' && at0 === 0 && workbook.sheets[targetIndex]!.rows.length <= count) {
    // 모든 행을 지워도 엑셀은 빈 시트로 남는다 — 모델은 빈 rows를 허용한다.
  }

  let formulaCells = 0;
  let movedCells = 0;
  let removedCells = 0;
  let merges = 0;
  const sheets: Sheet[] = workbook.sheets.map((sheet, index) => {
    let nextSheet = sheet;
    if (index === targetIndex) {
      const shifted = shiftSheet(sheet, axis, op, at0, count);
      nextSheet = shifted.sheet;
      movedCells = shifted.movedCells;
      removedCells = shifted.removedCells;
      merges = shifted.merges;
    }
    const rows: Cell[][] = nextSheet.rows.map((row) =>
      row.map((cell) => {
        if (!isFormula(cell.value)) return cell;
        const formula = cell.value.formula;
        const rewritten = transformFormulaReferences(formula, {
          targetSheet: sheetName,
          contextSheet: sheet.name,
          axis,
          op,
          at0,
          count,
        });
        if (rewritten === formula) return cell;
        formulaCells += 1;
        const nextValue: CellValue = { formula: rewritten };
        return { ...cell, value: nextValue };
      }),
    );
    return { ...nextSheet, rows };
  });

  return {
    workbook: { ...workbook, sheets },
    movedCells,
    removedCells,
    formulaCells,
    merges,
  };
}
