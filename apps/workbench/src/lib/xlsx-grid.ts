/**
 * XLSX 그리드 키보드 탐색·TSV 클립보드 순수 계산 — R1.1 M-1 / B3.
 *
 * - 방향키·Tab·Enter·Home/End·Ctrl+화살표 이동 규칙
 * - 셀/범위 → TSV 직렬화(인용부호 이스케이프), TSV → 행렬 파싱
 * 실제 쓰기는 호출자가 `xlsx.cell.set`·`xlsx.range.set` 등 계약 함수로 실행한다.
 */
import type { Cell, CellRange, Sheet } from '@pkpilot0026/xlsx';

export type NavAction =
  | 'up'
  | 'down'
  | 'left'
  | 'right'
  | 'tab'
  | 'shiftTab'
  | 'enter'
  | 'shiftEnter'
  | 'home'
  | 'end'
  | 'ctrlHome'
  | 'ctrlEnd'
  | 'ctrlUp'
  | 'ctrlDown'
  | 'ctrlLeft'
  | 'ctrlRight';

export interface GridBounds {
  readonly rowCount: number;
  readonly columnCount: number;
}

export interface CellPosition {
  readonly row: number;
  readonly column: number;
}

export interface KeyLikeForNav {
  readonly key: string;
  readonly ctrlKey?: boolean;
  readonly metaKey?: boolean;
  readonly shiftKey?: boolean;
  readonly altKey?: boolean;
}

/** 키 입력 → 탐색 동작. 탐색과 무관한 키는 null. */
export function navActionFor(event: KeyLikeForNav): NavAction | null {
  if (event.altKey === true) return null;
  const ctrl = event.ctrlKey === true || event.metaKey === true;
  const shift = event.shiftKey === true;
  switch (event.key) {
    case 'ArrowUp':
      return ctrl ? 'ctrlUp' : 'up';
    case 'ArrowDown':
      return ctrl ? 'ctrlDown' : 'down';
    case 'ArrowLeft':
      return ctrl ? 'ctrlLeft' : 'left';
    case 'ArrowRight':
      return ctrl ? 'ctrlRight' : 'right';
    case 'Tab':
      return shift ? 'shiftTab' : 'tab';
    case 'Enter':
      return shift ? 'shiftEnter' : 'enter';
    case 'Home':
      return ctrl ? 'ctrlHome' : 'home';
    case 'End':
      return ctrl ? 'ctrlEnd' : 'end';
    default:
      return null;
  }
}

function cellAt(sheet: Sheet | undefined, row: number, column: number): Cell | undefined {
  return sheet?.rows[row]?.[column];
}

/** 값이 있는 셀인가 — 빈 문자열도 "값 있음"이다(엑셀 데이터 경계와 같다). */
export function isFilledCell(sheet: Sheet | undefined, row: number, column: number): boolean {
  const cell = cellAt(sheet, row, column);
  return cell !== undefined && cell.value !== null;
}

/** 시트에서 값이 있는 마지막 행·열(없으면 −1). */
export function usedBounds(sheet: Sheet | undefined): { readonly lastRow: number; readonly lastColumn: number } {
  let lastRow = -1;
  let lastColumn = -1;
  if (sheet !== undefined) {
    sheet.rows.forEach((row, rowIndex) => {
      row.forEach((cell, columnIndex) => {
        if (cell.value === null) return;
        lastRow = Math.max(lastRow, rowIndex);
        lastColumn = Math.max(lastColumn, columnIndex);
      });
    });
  }
  return { lastRow, lastColumn };
}

/** Ctrl+화살표 — 인접 셀이 데이터면 그 연속 구간의 끝, 비면 다음 데이터, 없으면 시트 경계. */
function ctrlJump(
  sheet: Sheet | undefined,
  from: CellPosition,
  dr: number,
  dc: number,
  maxRow: number,
  maxCol: number,
): CellPosition {
  const inBounds = (row: number, column: number): boolean => row >= 0 && row <= maxRow && column >= 0 && column <= maxCol;
  let row = from.row + dr;
  let column = from.column + dc;
  if (!inBounds(row, column)) return from;
  if (isFilledCell(sheet, row, column)) {
    while (inBounds(row + dr, column + dc) && isFilledCell(sheet, row + dr, column + dc)) {
      row += dr;
      column += dc;
    }
    return { row, column };
  }
  let scanRow = row + dr;
  let scanColumn = column + dc;
  while (inBounds(scanRow, scanColumn)) {
    if (isFilledCell(sheet, scanRow, scanColumn)) return { row: scanRow, column: scanColumn };
    scanRow += dr;
    scanColumn += dc;
  }
  // 더 갈 데이터가 없다 — 그 방향의 시트 경계로.
  return {
    row: dr !== 0 ? (dr > 0 ? maxRow : 0) : from.row,
    column: dc !== 0 ? (dc > 0 ? maxCol : 0) : from.column,
  };
}

/** 키보드 탐색 결과 — 항상 그리드 경계 안의 셀을 돌려준다. */
export function navigateCell(
  sheet: Sheet | undefined,
  from: CellPosition,
  action: NavAction,
  bounds: GridBounds,
): CellPosition {
  const maxRow = Math.max(0, bounds.rowCount - 1);
  const maxCol = Math.max(0, bounds.columnCount - 1);
  const clampRow = (value: number): number => Math.min(Math.max(value, 0), maxRow);
  const clampCol = (value: number): number => Math.min(Math.max(value, 0), maxCol);
  switch (action) {
    case 'up':
      return { row: clampRow(from.row - 1), column: from.column };
    case 'down':
      return { row: clampRow(from.row + 1), column: from.column };
    case 'left':
      return { row: from.row, column: clampCol(from.column - 1) };
    case 'right':
      return { row: from.row, column: clampCol(from.column + 1) };
    case 'tab':
      return { row: from.row, column: clampCol(from.column + 1) };
    case 'shiftTab':
      return { row: from.row, column: clampCol(from.column - 1) };
    case 'enter':
      return { row: clampRow(from.row + 1), column: from.column };
    case 'shiftEnter':
      return { row: clampRow(from.row - 1), column: from.column };
    case 'home':
      return { row: from.row, column: 0 };
    case 'end': {
      const row = sheet?.rows[from.row];
      let last = -1;
      if (row !== undefined) {
        row.forEach((cell, columnIndex) => {
          if (cell.value !== null) last = Math.max(last, columnIndex);
        });
      }
      return { row: from.row, column: last >= 0 ? clampCol(last) : maxCol };
    }
    case 'ctrlHome':
      return { row: 0, column: 0 };
    case 'ctrlEnd': {
      const { lastRow, lastColumn } = usedBounds(sheet);
      return lastRow >= 0
        ? { row: clampRow(lastRow), column: clampCol(lastColumn) }
        : { row: maxRow, column: maxCol };
    }
    case 'ctrlUp':
      return ctrlJump(sheet, from, -1, 0, maxRow, maxCol);
    case 'ctrlDown':
      return ctrlJump(sheet, from, 1, 0, maxRow, maxCol);
    case 'ctrlLeft':
      return ctrlJump(sheet, from, 0, -1, maxRow, maxCol);
    case 'ctrlRight':
      return ctrlJump(sheet, from, 0, 1, maxRow, maxCol);
    default:
      return from;
  }
}

/** 셀 하나를 클립보드 문자열로 — 수식은 `=수식` 원문으로 복사한다. */
export function cellCopyText(cell: Cell | undefined): string {
  if (cell === undefined) return '';
  const value = cell.value;
  if (value === null) return '';
  if (typeof value === 'object') return `=${value.formula}`;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

function escapeTsvField(value: string): string {
  if (/[\t\n\r"]/.test(value)) return `"${value.replace(/"/g, '""')}"`;
  return value;
}

/** 행렬 → TSV. 탭·줄바꿈·따옴표가 든 값은 엑셀처럼 큰따옴표로 감싼다. */
export function matrixToTsv(matrix: readonly (readonly string[])[]): string {
  return matrix.map((row) => row.map(escapeTsvField).join('\t')).join('\n');
}

/** TSV → 행렬. 큰따옴표 필드(안의 `""`, 탭·줄바꿈)를 해석한다. 끝의 빈 줄은 버린다. */
export function parseTsv(text: string): string[][] {
  const source = text.replace(/\r\n?/g, '\n').replace(/\n+$/, '');
  if (source === '') return [];
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let quoted = false;
  let index = 0;
  while (index < source.length) {
    const char = source[index] as string;
    if (quoted) {
      if (char === '"') {
        if (source[index + 1] === '"') {
          field += '"';
          index += 2;
          continue;
        }
        quoted = false;
        index += 1;
        continue;
      }
      field += char;
      index += 1;
      continue;
    }
    if (char === '"' && field === '') {
      quoted = true;
      index += 1;
      continue;
    }
    if (char === '\t') {
      row.push(field);
      field = '';
      index += 1;
      continue;
    }
    if (char === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      index += 1;
      continue;
    }
    field += char;
    index += 1;
  }
  row.push(field);
  rows.push(row);
  return rows;
}

/** 현재 선택 범위 → TSV 문자열(복사·잘라내기 공용). */
export function rangeToTsv(sheet: Sheet | undefined, range: CellRange): string {
  if (sheet === undefined) return '';
  const rows: string[][] = [];
  for (let row = range.from.row; row <= range.to.row; row += 1) {
    const line: string[] = [];
    for (let column = range.from.column; column <= range.to.column; column += 1) {
      line.push(cellCopyText(sheet.rows[row]?.[column]));
    }
    rows.push(line);
  }
  return matrixToTsv(rows);
}
