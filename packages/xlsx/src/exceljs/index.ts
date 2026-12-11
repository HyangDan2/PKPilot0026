/**
 * ExcelJS(MIT) 드라이버 — Node 실행 전용.
 *
 * 모델 경계는 순수 TypeScript(`../model.js`)이고, 이 파일만 `node:buffer`와
 * `exceljs` 런타임에 접속한다. 순수 타입체크(`packages/xlsx/tsconfig.json`)에서는
 * 제외되고 `tsconfig.node.json`(+Vitest)에서 검증된다.
 */
import { Buffer } from 'node:buffer';
import ExcelJS from 'exceljs';

import { isFormula } from '../model.js';
import { parseCellAddress } from '../address.js';
import type { Cell, CellScalar, CellStyle, ColumnDefinition, Sheet, Workbook } from '../model.js';
import type { CodecCapabilities, XlsxCodec } from '../codec.js';

function parseAddress(ref: string): { row: number; column: number } {
  const parsed = parseCellAddress(ref);
  return parsed;
}

/* ── 색상 변환 ─────────────────────────────────────────────────────── */

function normalizeHex(input: string): string {
  const hex = input.replace(/^#/, '').toUpperCase();
  if (hex.length === 8) return `#${hex.slice(2)}`;
  if (hex.length === 6) return `#${hex}`;
  return `#${hex.padStart(6, '0').slice(-6)}`;
}

function argbToHex(color: Partial<ExcelJS.Color> | undefined): string | undefined {
  if (color === undefined) return undefined;
  const argb = color.argb;
  if (typeof argb !== 'string' || argb.length < 6) return undefined;
  return normalizeHex(argb);
}

function hexToArgb(hex: string): string {
  const clean = hex.replace(/^#/, '').toUpperCase();
  return clean.length === 8 ? clean : `FF${clean.padStart(6, '0')}`;
}

/* ── 셀 값 변환 ────────────────────────────────────────────────────── */

function scalarOf(value: unknown): CellScalar {
  if (value === null || value === undefined) return null;
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value;
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  return String(value);
}

function readCellValue(raw: ExcelJS.CellValue): ReturnType<typeof toValue> {
  return toValue(raw);
}

function toValue(raw: ExcelJS.CellValue): Cell['value'] {
  if (raw === null || raw === undefined) return null;
  if (raw instanceof Date) return raw.toISOString().slice(0, 10);
  if (typeof raw === 'string' || typeof raw === 'number' || typeof raw === 'boolean') return raw;

  if (typeof raw === 'object') {
    if ('formula' in raw && typeof raw.formula === 'string') {
      const cached = 'result' in raw ? scalarOf(raw.result) : null;
      return cached === null ? { formula: raw.formula } : { formula: raw.formula, result: cached as string | number | boolean };
    }
    if ('sharedFormula' in raw && typeof raw.sharedFormula === 'string') {
      const cached = 'result' in raw ? scalarOf(raw.result) : null;
      return cached === null ? { formula: raw.sharedFormula } : { formula: raw.sharedFormula, result: cached as string | number | boolean };
    }
    if ('richText' in raw && Array.isArray(raw.richText)) {
      return raw.richText.map((run) => run.text).join('');
    }
    if ('error' in raw) return String(raw.error);
    if ('text' in raw) return String(raw.text);
  }
  return String(raw);
}

function readStyle(cell: ExcelJS.Cell): CellStyle | undefined {
  const style: {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    color?: string;
    fill?: string;
    numFmt?: string;
    align?: 'left' | 'center' | 'right';
  } = {};

  if (cell.font?.bold === true) style.bold = true;
  if (cell.font?.italic === true) style.italic = true;
  if (cell.font?.underline === true) style.underline = true;
  const fontColor = argbToHex(cell.font?.color);
  if (fontColor !== undefined) style.color = fontColor;

  const fill = cell.fill;
  if (fill !== undefined && fill.type === 'pattern' && fill.pattern === 'solid') {
    const fillColor = argbToHex(fill.fgColor);
    if (fillColor !== undefined) style.fill = fillColor;
  }

  if (typeof cell.numFmt === 'string' && cell.numFmt !== 'General') style.numFmt = cell.numFmt;

  const horizontal = cell.alignment?.horizontal;
  if (horizontal === 'left' || horizontal === 'center' || horizontal === 'right') style.align = horizontal;

  return Object.keys(style).length === 0 ? undefined : style;
}

/* ── 읽기 ──────────────────────────────────────────────────────────── */

function readSheet(worksheet: ExcelJS.Worksheet): Sheet {
  const rowCount = worksheet.rowCount;
  const columnCount = worksheet.columnCount;
  const rows: Cell[][] = [];

  for (let r = 1; r <= rowCount; r += 1) {
    const row = worksheet.getRow(r);
    const cells: Cell[] = [];
    for (let c = 1; c <= columnCount; c += 1) {
      const cell = row.getCell(c);
      const value = readCellValue(cell.value);
      const style = readStyle(cell);
      const note = typeof cell.note === 'string' ? cell.note : undefined;
      const model: Cell = style === undefined
        ? { value }
        : { value, style };
      cells.push(note === undefined ? model : { ...model, note });
    }
    rows.push(cells);
  }

  const columns: ColumnDefinition[] = [];
  for (let c = 1; c <= columnCount; c += 1) {
    const column = worksheet.getColumn(c);
    columns.push({
      ...(typeof column.width === 'number' ? { width: column.width } : {}),
      ...(column.hidden === true ? { hidden: true } : {}),
    });
  }

  const view = worksheet.views?.[0];
  const frozen = view !== undefined && view.state === 'frozen'
    ? { rows: view.ySplit ?? 0, columns: view.xSplit ?? 0 }
    : undefined;

  const tabColor = argbToHex(worksheet.properties?.tabColor);
  const merges = worksheet.model.merges ?? [];

  // 병합 범위: ExcelJS는 병합된 모든 셀이 앵커 값을 돌려준다. 모델에서는 앵커만 값을 갖고
  // 나머지는 비우는 규약을 쓴다(쓰기-읽기 왕복 비교가 성립하려면 필요).
  for (const merge of merges) {
    const [from, to] = merge.split(':');
    if (from === undefined || to === undefined) continue;
    const start = parseAddress(from);
    const end = parseAddress(to);
    for (let r = start.row; r <= end.row; r += 1) {
      for (let c = start.column; c <= end.column; c += 1) {
        if (r === start.row && c === start.column) continue;
        const row = rows[r];
        if (row !== undefined && row[c] !== undefined) row[c] = { value: null };
      }
    }
  }

  return {
    name: worksheet.name,
    rows,
    columns,
    merges,
    ...(frozen === undefined ? {} : { frozen }),
    ...(tabColor === undefined ? {} : { tabColor }),
  };
}

export async function readXlsx(bytes: Uint8Array): Promise<Workbook> {
  const workbook = new ExcelJS.Workbook();
  const buffer = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  await workbook.xlsx.load(buffer as unknown as ExcelJS.Buffer);

  return {
    meta: {
      ...(workbook.title === undefined ? {} : { title: workbook.title }),
      ...(workbook.creator === undefined ? {} : { creator: workbook.creator }),
      ...(workbook.created instanceof Date ? { createdAt: workbook.created.toISOString() } : {}),
      generator: 'exceljs@4.4.0',
    },
    sheets: workbook.worksheets.map(readSheet),
  };
}

/* ── 쓰기 ──────────────────────────────────────────────────────────── */

function applyStyle(target: ExcelJS.Cell, style: CellStyle): void {
  const font: Partial<ExcelJS.Font> = {};
  if (style.bold === true) font.bold = true;
  if (style.italic === true) font.italic = true;
  if (style.underline === true) font.underline = true;
  if (style.color !== undefined) font.color = { argb: hexToArgb(style.color) } as ExcelJS.Color;
  if (Object.keys(font).length > 0) target.font = font;

  if (style.fill !== undefined) {
    target.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: hexToArgb(style.fill) } as ExcelJS.Color };
  }
  if (style.numFmt !== undefined) target.numFmt = style.numFmt;
  if (style.align !== undefined) target.alignment = { horizontal: style.align };
}

export async function writeXlsx(workbook: Workbook): Promise<Uint8Array> {
  const target = new ExcelJS.Workbook();
  if (workbook.meta.title !== undefined) target.title = workbook.meta.title;
  if (workbook.meta.creator !== undefined) target.creator = workbook.meta.creator;
  target.created = workbook.meta.createdAt === undefined ? new Date() : new Date(workbook.meta.createdAt);
  target.modified = target.created;
  target.lastModifiedBy = workbook.meta.generator ?? 'HD2Lab';

  for (const sheet of workbook.sheets) {
    const worksheet = target.addWorksheet(sheet.name);

    sheet.rows.forEach((row, rowIndex) => {
      row.forEach((cell, columnIndex) => {
        const targetCell = worksheet.getCell(rowIndex + 1, columnIndex + 1);
        const value = cell.value;
        if (isFormula(value)) {
          const result = value.result;
          targetCell.value = result === undefined || result === null
            ? { formula: value.formula }
            : { formula: value.formula, result };
        } else {
          targetCell.value = value;
        }
        if (cell.style !== undefined) applyStyle(targetCell, cell.style);
        if (cell.note !== undefined) targetCell.note = cell.note;
      });
    });

    sheet.columns?.forEach((column, columnIndex) => {
      const targetColumn = worksheet.getColumn(columnIndex + 1);
      if (column.width !== undefined) targetColumn.width = column.width;
      if (column.hidden === true) targetColumn.hidden = true;
    });

    for (const merge of sheet.merges ?? []) {
      worksheet.mergeCells(merge);
    }

    if (sheet.frozen !== undefined) {
      worksheet.views = [{ state: 'frozen', xSplit: sheet.frozen.columns, ySplit: sheet.frozen.rows }];
    }

    if (sheet.tabColor !== undefined) {
      worksheet.properties.tabColor = { argb: hexToArgb(sheet.tabColor) } as ExcelJS.Color;
    }
  }

  const buffer = await target.xlsx.writeBuffer();
  return new Uint8Array(buffer as unknown as ArrayBuffer);
}

export const excelJsCodec: XlsxCodec = { read: readXlsx, write: writeXlsx };

export const EXCELJS_CAPABILITIES: CodecCapabilities = {
  name: 'exceljs@4.4.0',
  license: 'MIT',
  formulas: true,
  cachedFormulaResults: true,
  numberFormats: true,
  fillsAndFonts: true,
  merges: true,
  frozenPanes: true,
  columnWidths: true,
  charts: false,
  conditionalFormatting: true,
  images: true,
  browserRuntime: 'bundle',
};
