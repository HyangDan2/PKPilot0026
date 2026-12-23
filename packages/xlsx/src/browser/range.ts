/**
 * 범위(Range) 연산 — B201 · B203 · B204.
 *
 * 순수 함수(원본 불변)이며, 좌표는 0-기반 (row, column)이다. 사용자 입력은
 * `A1`, `A1:C3`, `'매출 요약'!B2:D4` 같은 A1 표기를 그대로 받는다.
 *
 * 규약:
 * - 쓰기/서식/지우기는 범위 밖 셀을 건드리지 않는다(모델 밖으로 확장하지 않는다).
 * - 병합 영역 안의 슬레이브 셀에는 쓰지 않는다(엑셀과 같은 동작) — `skipped`로 보고한다.
 * - 병합/해제는 값을 잃지 않도록 앵커 값을 남기고 슬레이브 셀은 리더와 같은 규약으로 비운다.
 */
import { cellAddress, parseCellAddress } from '../address.js';
import { isFormula } from '../model.js';
import type { BorderLineStyle, Cell, CellBorder, CellStyle, CellValue, HAlign, Sheet, Workbook } from '../model.js';

import { parseCellInput } from './edit.js';
import { markStylePatchOrigin } from './style-provenance.js';

export interface CellPosition {
  readonly row: number;
  readonly column: number;
}

export interface CellRange {
  /** `시트!A1:B2`처럼 시트가 붙어 있으면 채워진다. */
  readonly sheet?: string;
  readonly from: CellPosition;
  readonly to: CellPosition;
}

/** 범위 입력 오류 — 명령 계층이 `INVALID_REQUEST`로 옮긴다. */
export class RangeInputError extends Error {
  readonly code: string;
  constructor(code: string, message: string) {
    super(message);
    this.name = 'RangeInputError';
    this.code = code;
  }
}

/** `A1`, `A1:B2`, `Sheet1!A1:B2`, `'매출 요약'!A1` → `CellRange`. */
export function parseRange(input: string): CellRange {
  const raw = input.trim();
  if (raw === '') throw new RangeInputError('empty-range', '범위를 입력하세요.');
  const bang = raw.lastIndexOf('!');
  let sheet: string | undefined;
  let body = raw;
  if (bang >= 0) {
    sheet = raw.slice(0, bang).trim().replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
    body = raw.slice(bang + 1).trim();
    if (sheet === '') throw new RangeInputError('empty-sheet', '시트 이름이 비어 있습니다.');
  }
  const parts = body.split(':');
  if (parts.length > 2) throw new RangeInputError('bad-range', `범위 표기가 잘못되었습니다: ${input}`);
  const first = parts[0] ?? '';
  const second = parts[1] ?? first;
  let start: CellPosition;
  let end: CellPosition;
  try {
    start = parseCellAddress(first);
    end = parseCellAddress(second);
  } catch {
    throw new RangeInputError('bad-range', `범위 표기가 잘못되었습니다: ${input}`);
  }
  const from = { row: Math.min(start.row, end.row), column: Math.min(start.column, end.column) };
  const to = { row: Math.max(start.row, end.row), column: Math.max(start.column, end.column) };
  return sheet === undefined ? { from, to } : { sheet, from, to };
}

export function rangeFromPositions(from: CellPosition, to: CellPosition): CellRange {
  return {
    from: { row: Math.min(from.row, to.row), column: Math.min(from.column, to.column) },
    to: { row: Math.max(from.row, to.row), column: Math.max(from.column, to.column) },
  };
}

export function rangeAddress(range: CellRange): string {
  const start = cellAddress(range.from.row, range.from.column);
  const end = cellAddress(range.to.row, range.to.column);
  return start === end ? start : `${start}:${end}`;
}

export function rangeCellCount(range: CellRange): number {
  return (range.to.row - range.from.row + 1) * (range.to.column - range.from.column + 1);
}

export function isSingleCell(range: CellRange): boolean {
  return range.from.row === range.to.row && range.from.column === range.to.column;
}

/** 두 범위가 겹치는지(경계 포함). */
export function rangesOverlap(a: CellRange, b: CellRange): boolean {
  return (
    a.from.row <= b.to.row &&
    b.from.row <= a.to.row &&
    a.from.column <= b.to.column &&
    b.from.column <= a.to.column
  );
}

/** `A1:B2` 문자열 → `CellRange`(시트 없음). */
export function parseMergeReference(reference: string): CellRange {
  return parseRange(reference);
}

function rangeOfMerge(reference: string): CellRange | null {
  try {
    return parseRange(reference);
  } catch {
    return null;
  }
}

/* ── 읽기 ──────────────────────────────────────────────────────────── */

export interface RangeCellView {
  readonly address: string;
  readonly row: number;
  readonly column: number;
  readonly value: CellValue;
  readonly text: string;
  readonly formula: string | null;
  readonly style: CellStyle | null;
}

export interface RangeReadStats {
  readonly cells: number;
  readonly filled: number;
  readonly formulas: number;
  readonly styled: number;
}

export interface RangeReadResult {
  readonly sheet: string;
  readonly address: string;
  readonly rows: ReadonlyArray<ReadonlyArray<RangeCellView>>;
  readonly stats: RangeReadStats;
}

function cellTextOf(value: CellValue): string {
  if (isFormula(value)) return value.result === undefined || value.result === null ? '' : String(value.result);
  return value === null ? '' : String(value);
}

/** 범위의 셀을 읽는다(데이터 밖은 빈 셀로 채운다). */
export function readRange(workbook: Workbook, sheetName: string, input: string): RangeReadResult {
  const sheet = workbook.sheets.find((candidate) => candidate.name === sheetName);
  if (sheet === undefined) throw new RangeInputError('no-sheet', `시트가 없습니다: ${sheetName}`);
  const parsed = parseRange(input);
  if (parsed.sheet !== undefined && parsed.sheet !== sheetName) {
    throw new RangeInputError('sheet-mismatch', `범위의 시트(${parsed.sheet})가 현재 시트(${sheetName})와 다릅니다.`);
  }
  const rows: RangeCellView[][] = [];
  let filled = 0;
  let formulas = 0;
  let styled = 0;
  for (let row = parsed.from.row; row <= parsed.to.row; row += 1) {
    const cells: RangeCellView[] = [];
    for (let column = parsed.from.column; column <= parsed.to.column; column += 1) {
      const cell = sheet.rows[row]?.[column];
      const value: CellValue = cell?.value ?? null;
      if (value !== null) filled += 1;
      if (isFormula(value)) formulas += 1;
      if (cell?.style !== undefined) styled += 1;
      cells.push({
        address: cellAddress(row, column),
        row,
        column,
        value,
        text: cellTextOf(value),
        formula: isFormula(value) ? value.formula : null,
        style: cell?.style ?? null,
      });
    }
    rows.push(cells);
  }
  return {
    sheet: sheetName,
    address: rangeAddress(parsed),
    rows,
    stats: { cells: rangeCellCount(parsed), filled, formulas, styled },
  };
}

/* ── 시트 행 조작 ──────────────────────────────────────────────────── */

function requireSheet(workbook: Workbook, sheetName: string): Sheet {
  const sheet = workbook.sheets.find((candidate) => candidate.name === sheetName);
  if (sheet === undefined) throw new RangeInputError('no-sheet', `시트가 없습니다: ${sheetName}`);
  return sheet;
}

function cloneRows(rows: readonly (readonly Cell[])[], rowCount: number, columnCount: number): Cell[][] {
  const next: Cell[][] = rows.map((row) => {
    const copy = [...row];
    while (copy.length < columnCount) copy.push({ value: null });
    return copy;
  });
  while (next.length < rowCount) next.push(Array.from({ length: columnCount }, () => ({ value: null })));
  return next;
}

/** (내부) 시트의 `rows`만 바꾼 워크북 — 다른 시트 객체는 그대로 둔다. */
function replaceSheetRows(workbook: Workbook, sheetName: string, rows: Cell[][]): Workbook {
  return replaceSheet(workbook, sheetName, (sheet) => ({ ...sheet, rows }));
}

function replaceSheet(workbook: Workbook, sheetName: string, update: (sheet: Sheet) => Sheet): Workbook {
  return {
    meta: workbook.meta,
    sheets: workbook.sheets.map((sheet) => (sheet.name === sheetName ? update(sheet) : sheet)),
  };
}

/* ── 병합 판정 ─────────────────────────────────────────────────────── */

export interface MergeOwner {
  readonly reference: string;
  readonly range: CellRange;
}

/** 병합 목록을 `CellRange`로 푼다(잘못된 참조는 건너뛴다). */
export function mergesOf(sheet: Sheet): MergeOwner[] {
  const out: MergeOwner[] = [];
  for (const reference of sheet.merges ?? []) {
    const range = rangeOfMerge(reference);
    if (range !== null) out.push({ reference, range });
  }
  return out;
}

/** 주어진 범위와 겹치는 병합 목록. */
export function mergesIntersecting(sheet: Sheet, range: CellRange): MergeOwner[] {
  return mergesOf(sheet).filter((merge) => rangesOverlap(merge.range, range));
}

function isSlaveOfMerge(merges: readonly MergeOwner[], position: CellPosition): boolean {
  return merges.some(
    (merge) =>
      rangesOverlap(merge.range, rangeFromPositions(position, position)) &&
      !(merge.range.from.row === position.row && merge.range.from.column === position.column),
  );
}

/** 위치가 병합 슬레이브 셀인지(앵커 제외) — 계약 `xlsx.range.*`가 같은 판정을 쓴다. */
export function isMergeSlave(sheet: Sheet, position: CellPosition): boolean {
  return isSlaveOfMerge(mergesOf(sheet), position);
}

/* ── 쓰기 ──────────────────────────────────────────────────────────── */

export interface RangeWriteResult {
  readonly workbook: Workbook;
  readonly address: string;
  readonly written: number;
  readonly skipped: number;
}

/**
 * 범위에 문자열 행렬을 쓴다. `values[i][j]`는 `=`로 시작하면 수식, 그 외에는
 * `parseCellInput` 규칙(숫자·불리언·텍스트)을 따른다.
 */
export function writeRange(
  workbook: Workbook,
  sheetName: string,
  input: string,
  values: ReadonlyArray<ReadonlyArray<string>>,
): RangeWriteResult {
  const sheet = requireSheet(workbook, sheetName);
  let range = parseRange(input);
  if (values.length === 0) throw new RangeInputError('empty-values', '쓸 값이 없습니다.');
  const matrixRows = values.length;
  const matrixColumns = values.reduce((max, row) => Math.max(max, row.length), 0);
  if (isSingleCell(range) && (matrixRows > 1 || matrixColumns > 1)) {
    // 단일 셀에 행렬을 주면 그 크기만큼 범위를 넓힌다(붙여넣기 동작).
    range = {
      from: range.from,
      to: { row: range.from.row + matrixRows - 1, column: range.from.column + matrixColumns - 1 },
    };
  }
  const rangeRows = range.to.row - range.from.row + 1;
  const rangeColumns = range.to.column - range.from.column + 1;
  if (matrixRows > rangeRows || matrixColumns > rangeColumns) {
    throw new RangeInputError(
      'matrix-too-large',
      `값 행렬(${matrixRows}×${matrixColumns})이 범위(${rangeRows}×${rangeColumns})보다 큽니다.`,
    );
  }

  const merges = mergesOf(sheet);
  let written = 0;
  let skipped = 0;
  let rows: Cell[][] = [];

  for (let rowOffset = 0; rowOffset < matrixRows; rowOffset += 1) {
    const valueRow = values[rowOffset] ?? [];
    for (let columnOffset = 0; columnOffset < valueRow.length; columnOffset += 1) {
      const row = range.from.row + rowOffset;
      const column = range.from.column + columnOffset;
      if (isSlaveOfMerge(merges, { row, column })) {
        skipped += 1;
        continue;
      }
      if (rows.length === 0) rows = cloneRows(sheet.rows, row + 1, column + 1);
      else if (rows.length < row + 1) rows = cloneRows(rows, row + 1, Math.max(column + 1, rows[0]?.length ?? 0));
      const targetRow = rows[row];
      if (targetRow === undefined) throw new RangeInputError('internal', '행을 만들 수 없습니다.');
      while (targetRow.length < column + 1) targetRow.push({ value: null });
      const existing = targetRow[column];
      const inputText = valueRow[columnOffset] ?? '';
      const value = parseCellInput(inputText);
      targetRow[column] = {
        value,
        ...(existing?.style === undefined ? {} : { style: existing.style }),
        ...(existing?.note === undefined ? {} : { note: existing.note }),
      };
      written += 1;
    }
  }

  const nextWorkbook = rows.length === 0 ? workbook : replaceSheetRows(workbook, sheetName, rows);
  return { workbook: nextWorkbook, address: rangeAddress(range), written, skipped };
}

export interface RangeClearOptions {
  /** `true`면 값만 지우고 서식은 남긴다. 기본 false(서식도 지운다). */
  readonly keepStyle?: boolean;
}

export interface RangeClearResult {
  readonly workbook: Workbook;
  readonly address: string;
  readonly cleared: number;
  readonly skipped: number;
}

/** 범위의 값을 비운다. 기본은 서식도 제거한다. */
export function clearRange(
  workbook: Workbook,
  sheetName: string,
  input: string,
  options: RangeClearOptions = {},
): RangeClearResult {
  const sheet = requireSheet(workbook, sheetName);
  const range = parseRange(input);
  const merges = mergesOf(sheet);
  const rows = cloneRows(sheet.rows, range.to.row + 1, range.to.column + 1);
  let cleared = 0;
  let skipped = 0;
  for (let row = range.from.row; row <= range.to.row; row += 1) {
    for (let column = range.from.column; column <= range.to.column; column += 1) {
      if (isSlaveOfMerge(merges, { row, column })) {
        skipped += 1;
        continue;
      }
      const targetRow = rows[row];
      if (targetRow === undefined) continue;
      const existing = targetRow[column];
      const keepStyle = options.keepStyle === true ? existing?.style : undefined;
      targetRow[column] = {
        value: null,
        ...(keepStyle === undefined ? {} : { style: keepStyle }),
        ...(existing?.note === undefined ? {} : { note: existing.note }),
      };
      cleared += 1;
    }
  }
  return { workbook: replaceSheetRows(workbook, sheetName, rows), address: rangeAddress(range), cleared, skipped };
}

/* ── 서식 ──────────────────────────────────────────────────────────── */

/** 기본 테두리 패치 — `null`은 해당 면/색 해제, `undefined`는 유지. */
export interface CellBorderPatch {
  /** 네 면 모두에 같은 선 스타일을 적용하는 단축(예: `thin`). `null`이면 네 면 모두 해제. */
  readonly all?: BorderLineStyle | null;
  readonly top?: BorderLineStyle | null;
  readonly right?: BorderLineStyle | null;
  readonly bottom?: BorderLineStyle | null;
  readonly left?: BorderLineStyle | null;
  /** 테두리 공통 색 `#RRGGBB`. `null`이면 자동/기본 색으로 해제. */
  readonly color?: string | null;
}

/** 부분 서식 패치 — `null`은 해당 서식 해제, `undefined`는 유지. */
export interface CellStylePatch {
  readonly bold?: boolean | null;
  readonly italic?: boolean | null;
  readonly underline?: boolean | null;
  readonly color?: string | null;
  readonly fill?: string | null;
  readonly numFmt?: string | null;
  /** `general`/`null`은 정렬 해제. */
  readonly align?: HAlign | 'general' | null;
  /** 글꼴명(예: `Arial`, `맑은 고딕`). `null`이면 기본 글꼴로 해제. */
  readonly fontFamily?: string | null;
  /** 글꼴 크기(pt, 1–409). `null`이면 기본 크기로 해제. */
  readonly fontSizePt?: number | null;
  /** 기본 테두리(네 면 공통 스타일·색). `null`이면 테두리 전체 해제. */
  readonly border?: CellBorderPatch | null;
}

export function mergeCellStyle(base: CellStyle | undefined, patch: CellStylePatch): CellStyle | undefined {
  const next: Record<string, unknown> = { ...(base ?? {}) };
  const apply = (key: string, value: unknown): void => {
    if (value === undefined) return;
    if (value === null || value === 'general') {
      delete next[key];
      return;
    }
    next[key] = value;
  };
  apply('bold', patch.bold);
  apply('italic', patch.italic);
  apply('underline', patch.underline);
  apply('color', normalizeColor(patch.color));
  apply('fill', normalizeColor(patch.fill));
  apply('numFmt', patch.numFmt);
  apply('align', patch.align);
  apply('fontFamily', normalizeFontFamily(patch.fontFamily));
  apply('fontSizePt', normalizeFontSize(patch.fontSizePt));
  if (patch.border !== undefined) {
    if (patch.border === null) {
      delete next['border'];
    } else {
      const mergedBorder = mergeCellBorder(next['border'] as CellBorder | undefined, patch.border);
      if (mergedBorder === undefined) delete next['border'];
      else next['border'] = mergedBorder;
    }
  }
  return Object.keys(next).length === 0 ? undefined : (next as CellStyle);
}

function mergeCellBorder(base: CellBorder | undefined, patch: CellBorderPatch): CellBorder | undefined {
  const sides: Record<'top' | 'right' | 'bottom' | 'left', BorderLineStyle | undefined> = {
    top: base?.top,
    right: base?.right,
    bottom: base?.bottom,
    left: base?.left,
  };
  if (patch.all !== undefined) {
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      sides[side] = patch.all === null ? undefined : patch.all;
    }
  }
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const value = patch[side];
    if (value === undefined) continue;
    sides[side] = value === null ? undefined : value;
  }
  const hasSide = sides.top !== undefined || sides.right !== undefined || sides.bottom !== undefined || sides.left !== undefined;
  if (!hasSide) return undefined;
  const color = patch.color === undefined ? base?.color : (normalizeColor(patch.color) ?? undefined);
  const out: { top?: BorderLineStyle; right?: BorderLineStyle; bottom?: BorderLineStyle; left?: BorderLineStyle; color?: string } = {};
  if (sides.top !== undefined) out.top = sides.top;
  if (sides.right !== undefined) out.right = sides.right;
  if (sides.bottom !== undefined) out.bottom = sides.bottom;
  if (sides.left !== undefined) out.left = sides.left;
  if (color !== undefined) out.color = color;
  return out;
}

function normalizeFontFamily(value: string | null | undefined): string | null | undefined {
  if (value === null || value === undefined) return value;
  const trimmed = value.trim();
  if (trimmed === '') return null;
  if (trimmed.length > 64) {
    throw new RangeInputError('bad-font-family', `글꼴명은 64자 이하여야 합니다: ${value}`);
  }
  return trimmed;
}

function normalizeFontSize(value: number | null | undefined): number | null | undefined {
  if (value === null || value === undefined) return value;
  if (typeof value !== 'number' || !Number.isFinite(value) || value < 1 || value > 409) {
    throw new RangeInputError('bad-font-size', `글꼴 크기는 1–409pt 숫자여야 합니다: ${String(value)}`);
  }
  return value;
}

function normalizeColor(value: string | null | undefined): string | null | undefined {
  if (value === null || value === undefined) return value;
  const trimmed = value.trim();
  if (trimmed === '') return null;
  const hex = trimmed.replace(/^#/, '').toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(hex)) {
    throw new RangeInputError('bad-color', `색은 #RRGGBB 형식이어야 합니다: ${value}`);
  }
  return `#${hex}`;
}

export interface RangeStyleResult {
  readonly workbook: Workbook;
  readonly address: string;
  readonly styled: number;
  readonly skipped: number;
}

/** 범위에 서식 패치를 적용한다(기존 서식은 병합). */
export function setRangeStyle(
  workbook: Workbook,
  sheetName: string,
  input: string,
  patch: CellStylePatch,
): RangeStyleResult {
  const sheet = requireSheet(workbook, sheetName);
  const range = parseRange(input);
  const merges = mergesOf(sheet);
  const rows = cloneRows(sheet.rows, range.to.row + 1, range.to.column + 1);
  let styled = 0;
  let skipped = 0;
  for (let row = range.from.row; row <= range.to.row; row += 1) {
    for (let column = range.from.column; column <= range.to.column; column += 1) {
      if (isSlaveOfMerge(merges, { row, column })) {
        skipped += 1;
        continue;
      }
      const targetRow = rows[row];
      if (targetRow === undefined) continue;
      const existing = targetRow[column];
      const style = mergeCellStyle(existing?.style, patch);
      targetRow[column] = {
        value: existing?.value ?? null,
        ...(style === undefined ? {} : { style }),
        ...(existing?.note === undefined ? {} : { note: existing.note }),
      };
      styled += 1;
    }
  }
  return { workbook: replaceSheetRows(workbook, sheetName, rows), address: rangeAddress(range), styled, skipped };
}

/* ── 계약 `xlsx.range.*`용 타입 값 연산 ─────────────────────────── */

function sameModelValue(a: CellValue, b: CellValue): boolean {
  if (isFormula(a) || isFormula(b)) {
    if (!isFormula(a) || !isFormula(b)) return false;
    return a.formula === b.formula && (a.result ?? null) === (b.result ?? null);
  }
  return a === b;
}

export interface TypedRangeResult {
  readonly workbook: Workbook;
  readonly address: string;
  /** 값/서식이 실제로 달라진 셀 수(No-op이면 0). */
  readonly changed: number;
  /** 병합 슬레이브로 건너뛴 셀 수. */
  readonly skipped: number;
}

function cloneSheetRows(sheet: Sheet, minRows: number, minColumns: number): Cell[][] {
  const columnCount = Math.max(minColumns, sheet.rows.reduce((max, row) => Math.max(max, row.length), 0));
  const rowCount = Math.max(minRows, sheet.rows.length);
  const rows: Cell[][] = sheet.rows.map((row) => {
    const copy = [...row];
    while (copy.length < columnCount) copy.push({ value: null });
    return copy;
  });
  while (rows.length < rowCount) rows.push(Array.from({ length: columnCount }, () => ({ value: null })));
  return rows;
}

/**
 * 계약 `xlsx.range.set` — 타입 값 행렬을 `range`에 쓴다. `values`는 `range` 크기와 정확히
 * 같아야 하며(불일치 `RangeInputError('size-mismatch')`), 병합 슬레이브는 건너뛴다.
 * 기존 셀 서식·메모는 보존하고, `changed`는 값이 실제로 달라진 셀만 센다.
 */
export function writeRangeValues(
  workbook: Workbook,
  sheetName: string,
  range: CellRange,
  values: ReadonlyArray<ReadonlyArray<CellValue>>,
): TypedRangeResult {
  const sheet = requireSheet(workbook, sheetName);
  const rangeRows = range.to.row - range.from.row + 1;
  const rangeColumns = range.to.column - range.from.column + 1;
  if (values.length !== rangeRows || values.some((row) => row.length !== rangeColumns)) {
    throw new RangeInputError(
      'size-mismatch',
      `값 행렬 크기가 범위 ${rangeAddress(range)}(${rangeRows}×${rangeColumns})와 맞지 않습니다.`,
    );
  }
  const merges = mergesOf(sheet);
  let rows: Cell[][] | null = null;
  let changed = 0;
  let skipped = 0;
  for (let rowOffset = 0; rowOffset < rangeRows; rowOffset += 1) {
    const valueRow = values[rowOffset] ?? [];
    for (let columnOffset = 0; columnOffset < rangeColumns; columnOffset += 1) {
      const row = range.from.row + rowOffset;
      const column = range.from.column + columnOffset;
      if (isSlaveOfMerge(merges, { row, column })) {
        skipped += 1;
        continue;
      }
      const existing = rows === null ? sheet.rows[row]?.[column] : rows[row]?.[column];
      const nextValue = valueRow[columnOffset] ?? null;
      if (existing !== undefined && sameModelValue(existing.value, nextValue)) continue;
      if (rows === null) {
        // 값 행렬 전체가 놓일 자리를 미리 확보한다(시트 행·열 확장).
        rows = cloneSheetRows(sheet, range.to.row + 1, range.to.column + 1);
      }
      const targetRow = rows[row];
      if (targetRow === undefined) throw new RangeInputError('internal', '행을 만들 수 없습니다.');
      while (targetRow.length <= column) targetRow.push({ value: null });
      const current = targetRow[column];
      targetRow[column] = {
        value: nextValue,
        ...(current?.style === undefined ? {} : { style: current.style }),
        ...(current?.note === undefined ? {} : { note: current.note }),
      };
      changed += 1;
    }
  }
  return {
    workbook: rows === null ? workbook : replaceSheetRows(workbook, sheetName, rows),
    address: rangeAddress(range),
    changed,
    skipped,
  };
}

export type RangeClearMode = 'all' | 'contents' | 'styles';

/** 계약 `xlsx.range.clear` — `contents`(값만), `styles`(서식만), `all`(값+서식). 메모는 유지. */
export function clearRangeValues(
  workbook: Workbook,
  sheetName: string,
  range: CellRange,
  mode: RangeClearMode,
): TypedRangeResult {
  const sheet = requireSheet(workbook, sheetName);
  const merges = mergesOf(sheet);
  let rows: Cell[][] | null = null;
  let changed = 0;
  let skipped = 0;
  for (let row = range.from.row; row <= range.to.row; row += 1) {
    for (let column = range.from.column; column <= range.to.column; column += 1) {
      if (isSlaveOfMerge(merges, { row, column })) {
        skipped += 1;
        continue;
      }
      const source = rows === null ? sheet.rows[row] : rows[row];
      const existing = source?.[column];
      if (existing === undefined) continue;
      if (mode === 'contents' && existing.value === null) continue;
      if (mode === 'styles' && existing.style === undefined) continue;
      if (mode === 'all' && existing.value === null && existing.style === undefined) continue;
      if (rows === null) rows = cloneSheetRows(sheet, sheet.rows.length, 0);
      const targetRow = rows[row];
      if (targetRow === undefined) continue;
      if (mode === 'contents') {
        targetRow[column] = {
          value: null,
          ...(existing.style === undefined ? {} : { style: existing.style }),
          ...(existing.note === undefined ? {} : { note: existing.note }),
        };
      } else if (mode === 'styles') {
        targetRow[column] = {
          value: existing.value,
          ...(existing.note === undefined ? {} : { note: existing.note }),
        };
      } else {
        targetRow[column] = {
          value: null,
          ...(existing.note === undefined ? {} : { note: existing.note }),
        };
      }
      changed += 1;
    }
  }
  return {
    workbook: rows === null ? workbook : replaceSheetRows(workbook, sheetName, rows),
    address: rangeAddress(range),
    changed,
    skipped,
  };
}

/** 계약 `xlsx.range.style` — `CellStylePatch` 10필드 패치. 변경 셀만 센다(No-op이면 행 확장 없음). */
export function styleRangeValues(
  workbook: Workbook,
  sheetName: string,
  range: CellRange,
  patch: CellStylePatch,
): TypedRangeResult {
  const sheet = requireSheet(workbook, sheetName);
  const merges = mergesOf(sheet);
  let rows: Cell[][] | null = null;
  let changed = 0;
  let skipped = 0;
  for (let row = range.from.row; row <= range.to.row; row += 1) {
    for (let column = range.from.column; column <= range.to.column; column += 1) {
      if (isSlaveOfMerge(merges, { row, column })) {
        skipped += 1;
        continue;
      }
      const source = rows === null ? sheet.rows[row] : rows[row];
      const existing = source?.[column];
      const nextStyle = mergeCellStyle(existing?.style, patch);
      if (JSON.stringify(nextStyle ?? null) === JSON.stringify(existing?.style ?? null)) continue;
      if (rows === null) {
        rows = cloneSheetRows(sheet, Math.max(sheet.rows.length, row + 1), column + 1);
      }
      while (rows.length <= row) rows.push([]);
      const targetRow = rows[row];
      if (targetRow === undefined) continue;
      while (targetRow.length <= column) targetRow.push({ value: null });
      const current = targetRow[column];
      targetRow[column] = {
        value: current?.value ?? null,
        ...(nextStyle === undefined ? {} : { style: nextStyle }),
        ...(current?.note === undefined ? {} : { note: current.note }),
      };
      // 이 셀 주소에서 서식 패치만 맞았다는 표식 — 저장 시 원본 xf 파생에 쓴다.
      markStylePatchOrigin(nextStyle, sheet.name, cellAddress(row, column));
      changed += 1;
    }
  }
  return {
    workbook: rows === null ? workbook : replaceSheetRows(workbook, sheetName, rows),
    address: rangeAddress(range),
    changed,
    skipped,
  };
}

/* ── 병합 ──────────────────────────────────────────────────────────── */

export interface MergeResult {
  readonly workbook: Workbook;
  readonly address: string;
  readonly merges: readonly string[];
}

/**
 * 셀 병합 — 이미 있는 병합과 겹치면 `overlap`. 슬레이브 값·서식은 비운다.
 *
 * 리더가 병합 슬레이브 셀을 `{ value: null }`로 돌려주므로(앵커만 값 보유) 모델도 같은
 * 규약을 따른다 — 병합 후 저장·재개방에서 차이가 나지 않도록.
 */
export function mergeRange(workbook: Workbook, sheetName: string, input: string): MergeResult {
  const sheet = requireSheet(workbook, sheetName);
  const range = parseRange(input);
  if (isSingleCell(range)) {
    throw new RangeInputError('single-cell', '한 셀만으로는 병합할 수 없습니다.');
  }
  const existing = mergesOf(sheet);
  for (const merge of existing) {
    if (rangesOverlap(merge.range, range)) {
      if (merge.range.from.row === range.from.row && merge.range.from.column === range.from.column &&
          merge.range.to.row === range.to.row && merge.range.to.column === range.to.column) {
        throw new RangeInputError('already-merged', `이미 병합된 범위입니다: ${merge.reference}`);
      }
      throw new RangeInputError('overlap', `기존 병합(${merge.reference})과 겹칩니다.`);
    }
  }
  const rows = cloneRows(sheet.rows, range.to.row + 1, range.to.column + 1);
  for (let row = range.from.row; row <= range.to.row; row += 1) {
    for (let column = range.from.column; column <= range.to.column; column += 1) {
      if (row === range.from.row && column === range.from.column) continue;
      const targetRow = rows[row];
      if (targetRow === undefined) continue;
      const cell = targetRow[column];
      if (cell?.value === null || cell?.value === undefined) continue;
      targetRow[column] = { value: null };
    }
  }
  const reference = rangeAddress(range);
  const merges = [...(sheet.merges ?? []), reference];
  return {
    workbook: replaceSheet(workbook, sheetName, (candidate) => ({ ...candidate, rows, merges })),
    address: reference,
    merges,
  };
}

/** 범위와 겹치는 병합을 해제한다(엑셀과 같은 "선택 영역 해제"). */
export function unmergeRange(workbook: Workbook, sheetName: string, input: string): MergeResult {
  const sheet = requireSheet(workbook, sheetName);
  const range = parseRange(input);
  const existing = sheet.merges ?? [];
  const matches = mergesIntersecting(sheet, range);
  if (matches.length === 0) {
    throw new RangeInputError('no-merge', `${rangeAddress(range)}에 병합이 없습니다.`);
  }
  const remove = new Set(matches.map((merge) => merge.reference));
  const merges = existing.filter((reference) => !remove.has(reference));
  return {
    workbook: {
      meta: workbook.meta,
      sheets: workbook.sheets.map((candidate) => {
        if (candidate.name !== sheetName) return candidate;
        if (merges.length === 0) {
          const { merges: _drop, ...rest } = candidate;
          return rest;
        }
        return { ...candidate, merges };
      }),
    },
    address: rangeAddress(range),
    merges,
  };
}

/** 선택 위치를 포함하는 병합(없으면 `null`). */
export function mergeContaining(sheet: Sheet, position: CellPosition): MergeOwner | null {
  const point = rangeFromPositions(position, position);
  return mergesOf(sheet).find((merge) => rangesOverlap(merge.range, point)) ?? null;
}

/* ── 값 행렬 파서 (붙여넣기·명령 입력) ─────────────────────────────── */

/**
 * 여러 줄 텍스트를 값 행렬로 바꾼다. 셀 구분은 탭 우선, 탭이 없고 쉼표가 있으면 쉼표.
 * 빈 줄은 빈 행으로 유지한다(붙여넣기 위치 정렬).
 */
export function parseMatrixText(input: string): string[][] {
  const text = input.replace(/\r\n?/g, '\n');
  const rows = text.split('\n');
  if (rows.length === 1 && rows[0] !== undefined && rows[0].includes('\t') === false && rows[0].includes(',') === true) {
    return [rows[0].split(',').map((cell) => cell.trim())];
  }
  return rows.map((row) => row.split('\t'));
}

