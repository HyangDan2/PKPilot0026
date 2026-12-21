/**
 * 모델 편집 — 순수 함수(원본 불변).
 *
 * `Workbook`은 읽기 전용 타입이므로 편집은 항상 새 객체를 만든다. 이 규약이
 * "저장 실패 시 원본 문서 보호"(B102)의 바탕이 된다 — 실패한 경로는 새 객체만 버린다.
 */
import { cellAddress, parseCellAddress } from '../address.js';
import { isFormula, normalizeFormula } from '../model.js';
import type { Cell, CellStyle, CellValue, Sheet, Workbook } from '../model.js';

/** 모든 행을 같은 열 수로 맞춘 사각형 시트. */
export function normalizeSheet(sheet: Sheet): Sheet {
  const columnCount = sheet.rows.reduce((max, row) => Math.max(max, row.length), 0);
  return {
    ...sheet,
    rows: sheet.rows.map((row) => {
      if (row.length === columnCount) return row;
      const next = [...row];
      while (next.length < columnCount) next.push({ value: null });
      return next;
    }),
  };
}

export function findSheet(workbook: Workbook, name: string): Sheet | undefined {
  return workbook.sheets.find((sheet) => sheet.name === name);
}

export function sheetNames(workbook: Workbook): string[] {
  return workbook.sheets.map((sheet) => sheet.name);
}

export function firstSheetName(workbook: Workbook): string | undefined {
  return workbook.sheets[0]?.name;
}

export function getCell(workbook: Workbook, sheetName: string, reference: string): Cell | undefined {
  const sheet = findSheet(workbook, sheetName);
  if (sheet === undefined) return undefined;
  const { row, column } = parseCellAddress(reference);
  return sheet.rows[row]?.[column];
}

/** 셀 주소 입력을 정규화한다(`b3` → `B3`). 잘못된 주소는 `null`. */
export function normalizeCellRef(reference: string): string | null {
  try {
    const { row, column } = parseCellAddress(reference);
    return cellAddress(row, column);
  } catch {
    return null;
  }
}

/** 사용자가 입력한 문자열을 셀 값으로 해석한다(`=` 접두사는 수식). */
export function parseCellInput(input: string): CellValue {
  const trimmed = input.trim();
  if (trimmed === '') return null;
  if (trimmed.startsWith('=')) {
    const formula = normalizeFormula(trimmed);
    return formula === '' ? null : { formula };
  }
  if (/^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(trimmed)) return Number(trimmed);
  if (trimmed.toUpperCase() === 'TRUE') return true;
  if (trimmed.toUpperCase() === 'FALSE') return false;
  return input;
}

function replaceSheet(workbook: Workbook, name: string, next: Sheet): Workbook {
  return {
    meta: workbook.meta,
    sheets: workbook.sheets.map((sheet) => (sheet.name === name ? next : sheet)),
  };
}


/** 셀 값(과 선택적 서식)을 쓴다. 행/열이 모자라면 빈 셀로 늘린다. */
export function setCellValue(
  workbook: Workbook,
  sheetName: string,
  reference: string,
  value: CellValue,
  style?: CellStyle,
): Workbook {
  const sheet = findSheet(workbook, sheetName);
  if (sheet === undefined) throw new Error(`시트가 없습니다: ${sheetName}`);
  const position = parseCellAddress(reference);
  const columnCount = Math.max(
    sheet.rows.reduce((max, row) => Math.max(max, row.length), 0),
    position.column + 1,
  );

  const rows: Cell[][] = sheet.rows.map((row) => {
    const next = [...row];
    while (next.length < columnCount) next.push({ value: null });
    return next;
  });
  while (rows.length <= position.row) rows.push(Array.from({ length: columnCount }, () => ({ value: null })));

  const targetRow = rows[position.row];
  if (targetRow === undefined) throw new Error('행을 만들 수 없습니다.');
  const existing = targetRow[position.column];
  const nextStyle = style ?? existing?.style;
  const nextCell: Cell = {
    value,
    ...(nextStyle === undefined ? {} : { style: nextStyle }),
    ...(existing?.note === undefined ? {} : { note: existing.note }),
  };
  targetRow[position.column] = nextCell;

  return replaceSheet(workbook, sheetName, { ...sheet, rows });
}

/** 입력 문자열(`=` 포함)을 해석해 셀에 쓴다. */
export function setCellInput(
  workbook: Workbook,
  sheetName: string,
  reference: string,
  input: string,
): { workbook: Workbook; cell: Cell } {
  const value = parseCellInput(input);
  const next = setCellValue(workbook, sheetName, reference, value);
  const cell = getCell(next, sheetName, reference);
  if (cell === undefined) throw new Error('셀을 찾을 수 없습니다.');
  return { workbook: next, cell };
}

/** 셀 서식만 바꾼다. */
export function setCellStyle(
  workbook: Workbook,
  sheetName: string,
  reference: string,
  style: CellStyle | undefined,
): Workbook {
  const sheet = findSheet(workbook, sheetName);
  if (sheet === undefined) throw new Error(`시트가 없습니다: ${sheetName}`);
  const position = parseCellAddress(reference);
  const rows = sheet.rows.map((row, rowIndex) => {
    if (rowIndex !== position.row) return row;
    const nextRow = [...row];
    const existing = nextRow[position.column];
    const value = existing?.value ?? null;
    nextRow[position.column] = {
      value,
      ...(style === undefined ? {} : { style }),
      ...(existing?.note === undefined ? {} : { note: existing.note }),
    };
    return nextRow;
  });
  return replaceSheet(workbook, sheetName, { ...sheet, rows });
}

/** 셀을 비운다(서식도 제거). */
export function clearCell(workbook: Workbook, sheetName: string, reference: string): Workbook {
  return setCellStyle(workbook, sheetName, reference, undefined);
}

export type SheetNameProblem = 'empty' | 'too-long' | 'invalid-char' | 'duplicate' | 'quoted';

/** 시트 이름 규칙 검사. 문제가 없으면 `null`. */
export function validateSheetName(name: string, existing: readonly string[]): SheetNameProblem | null {
  const trimmed = name.trim();
  if (trimmed === '') return 'empty';
  if (trimmed.length > 31) return 'too-long';
  if (/[[\]:*?/\\]/.test(trimmed)) return 'invalid-char';
  if (trimmed.startsWith("'") || trimmed.endsWith("'")) return 'quoted';
  const lowered = trimmed.toLowerCase();
  if (existing.some((candidate) => candidate.trim().toLowerCase() === lowered)) return 'duplicate';
  return null;
}

/** 시트를 추가할 때 쓸 결정적 이름(빈 이름·중복 → 자동 번호, 금지 문자 정리, 31자 절단). */
export function nextSheetName(workbook: Workbook, requestedName: string): string {
  const base = requestedName.trim() === '' ? 'Sheet' : requestedName.trim().replace(/[[\]:*?/\\']/g, ' ').trim();
  const safeBase = base === '' ? 'Sheet' : base;
  let name = safeBase.slice(0, 31);
  let counter = 2;
  while (findSheet(workbook, name) !== undefined) {
    const suffix = String(counter);
    name = `${safeBase.slice(0, Math.max(1, 31 - suffix.length))}${suffix}`;
    counter += 1;
  }
  return name;
}

/** 시트를 추가한다(끝에). 이름이 중복이면 자동 번호를 붙인다. */
export function addSheet(workbook: Workbook, requestedName: string): Workbook {
  const name = nextSheetName(workbook, requestedName);
  return {
    meta: workbook.meta,
    sheets: [...workbook.sheets, { name, rows: [] }],
  };
}

/** 시트를 지정 위치(index, 0-based)에 삽입한다. index === length면 끝 추가. */
export function addSheetAt(
  workbook: Workbook,
  requestedName: string,
  index: number,
): { readonly workbook: Workbook; readonly name: string; readonly index: number } {
  const name = nextSheetName(workbook, requestedName);
  const at = index < 0 || index > workbook.sheets.length ? workbook.sheets.length : index;
  const sheets = [...workbook.sheets];
  sheets.splice(at, 0, { name, rows: [] });
  return { workbook: { meta: workbook.meta, sheets }, name, index: at };
}

/** 시트 이름을 바꾼다. */
export function renameSheet(workbook: Workbook, from: string, to: string): Workbook {
  const sheet = findSheet(workbook, from);
  if (sheet === undefined) throw new Error(`시트가 없습니다: ${from}`);
  const others = workbook.sheets.filter((candidate) => candidate.name !== from).map((candidate) => candidate.name);
  const problem = validateSheetName(to, others);
  if (problem !== null) throw new Error(`시트 이름을 쓸 수 없습니다: ${problem}`);
  return {
    meta: workbook.meta,
    sheets: workbook.sheets.map((candidate) => (candidate.name === from ? { ...candidate, name: to } : candidate)),
  };
}

/** 시트를 지운다(마지막 시트는 지우지 않는다). */
export function removeSheet(workbook: Workbook, name: string): Workbook {
  if (workbook.sheets.length <= 1) throw new Error('마지막 시트는 지울 수 없습니다.');
  if (findSheet(workbook, name) === undefined) throw new Error(`시트가 없습니다: ${name}`);
  return { meta: workbook.meta, sheets: workbook.sheets.filter((sheet) => sheet.name !== name) };
}

/** 시트 안의 값을 가진 셀 목록. */
export function listCells(sheet: Sheet): Array<{ address: string; row: number; column: number; cell: Cell }> {
  const out: Array<{ address: string; row: number; column: number; cell: Cell }> = [];
  sheet.rows.forEach((row, rowIndex) => {
    row.forEach((cell, columnIndex) => {
      if (cell.value === null && cell.style === undefined) return;
      out.push({ address: cellAddress(rowIndex, columnIndex), row: rowIndex, column: columnIndex, cell });
    });
  });
  return out;
}

/** 수식 셀만 모은다. */
export function listFormulas(sheet: Sheet): Array<{ address: string; formula: string; result: CellValue }> {
  const out: Array<{ address: string; formula: string; result: CellValue }> = [];
  sheet.rows.forEach((row, rowIndex) => {
    row.forEach((cell, columnIndex) => {
      if (!isFormula(cell.value)) return;
      out.push({ address: cellAddress(rowIndex, columnIndex), formula: cell.value.formula, result: cell.value.result ?? null });
    });
  });
  return out;
}

/** 셀 서식 요약 태그(UI·리포트 공용). */
export function styleTags(style: CellStyle | undefined): string[] {
  if (style === undefined) return [];
  const tags: string[] = [];
  if (style.bold === true) tags.push('bold');
  if (style.italic === true) tags.push('italic');
  if (style.underline === true) tags.push('underline');
  if (style.color !== undefined) tags.push(`color ${style.color}`);
  if (style.fill !== undefined) tags.push(`fill ${style.fill}`);
  if (style.numFmt !== undefined) tags.push(`numFmt ${style.numFmt}`);
  if (style.align !== undefined) tags.push(`align ${style.align}`);
  return tags;
}
