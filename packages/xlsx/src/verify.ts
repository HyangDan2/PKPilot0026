import { cellText, isFormula } from './model.js';
import type { Cell, Sheet, Workbook } from './model.js';

export interface WorkbookDiff {
  readonly path: string;
  readonly expected: string;
  readonly actual: string;
}

export interface DiffOptions {
  /** 스타일 차이까지 비교(기본 `true`). */
  readonly compareStyles?: boolean;
  /** 수식 캐시 결과 비교(기본 `false` — 엑셀 재계산 값을 신뢰하지 않는다). */
  readonly compareFormulaResults?: boolean;
}

export interface WorkbookSummary {
  readonly sheets: number;
  readonly rows: number;
  readonly cells: number;
  readonly formulas: number;
  readonly merges: number;
}

function styleKey(style: Cell['style']): string {
  if (style === undefined) return '';
  return JSON.stringify(style, Object.keys(style).sort());
}

function cellKey(cell: Cell | undefined, options: DiffOptions): string {
  const normalized: Cell = cell ?? { value: null };
  const value = isFormula(normalized.value)
    ? `=${normalized.value.formula}|${options.compareFormulaResults === true ? cellText(normalized.value) : ''}`
    : `=${cellText(normalized.value)}`;
  return options.compareStyles === false ? value : `${value}~${styleKey(normalized.style)}`;
}

function diffSheets(expected: Sheet, actual: Sheet, options: DiffOptions): WorkbookDiff[] {
  const diffs: WorkbookDiff[] = [];
  const rowCount = Math.max(expected.rows.length, actual.rows.length);
  for (let r = 0; r < rowCount; r += 1) {
    const expectedRow = expected.rows[r] ?? [];
    const actualRow = actual.rows[r] ?? [];
    const colCount = Math.max(expectedRow.length, actualRow.length);
    for (let c = 0; c < colCount; c += 1) {
      const e = cellKey(expectedRow[c], options);
      const a = cellKey(actualRow[c], options);
      if (e !== a) {
        diffs.push({ path: `${expected.name}!R${r + 1}C${c + 1}`, expected: e, actual: a });
      }
    }
  }
  const expectedMerges = expected.merges ?? [];
  const actualMerges = actual.merges ?? [];
  if (expectedMerges.join('|') !== actualMerges.join('|')) {
    diffs.push({
      path: `${expected.name}#merges`,
      expected: expectedMerges.join('|'),
      actual: actualMerges.join('|'),
    });
  }
  return diffs;
}

/** 두 워크북 모델의 차이를 수집한다(왕복 PoC 검증용). */
export function diffWorkbooks(expected: Workbook, actual: Workbook, options: DiffOptions = {}): WorkbookDiff[] {
  const diffs: WorkbookDiff[] = [];
  if (expected.sheets.length !== actual.sheets.length) {
    diffs.push({
      path: '#sheets',
      expected: String(expected.sheets.length),
      actual: String(actual.sheets.length),
    });
  }
  const sheetCount = Math.min(expected.sheets.length, actual.sheets.length);
  for (let i = 0; i < sheetCount; i += 1) {
    const e = expected.sheets[i];
    const a = actual.sheets[i];
    if (e === undefined || a === undefined) continue;
    if (e.name !== a.name) {
      diffs.push({ path: `#sheet[${i}].name`, expected: e.name, actual: a.name });
      continue;
    }
    diffs.push(...diffSheets(e, a, options));
  }
  return diffs;
}

export function workbookSummary(workbook: Workbook): WorkbookSummary {
  let rows = 0;
  let cells = 0;
  let formulas = 0;
  let merges = 0;
  for (const sheet of workbook.sheets) {
    rows += sheet.rows.length;
    merges += sheet.merges?.length ?? 0;
    for (const row of sheet.rows) {
      cells += row.length;
      for (const cell of row) {
        if (isFormula(cell.value)) formulas += 1;
      }
    }
  }
  return { sheets: workbook.sheets.length, rows, cells, formulas, merges };
}
