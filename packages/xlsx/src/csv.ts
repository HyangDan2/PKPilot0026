import { cellText } from './model.js';
import type { Sheet } from './model.js';

export interface CsvOptions {
  /** 필드 구분자(기본 `,`). */
  readonly delimiter?: string;
  /** Excel 한글 호환을 위한 UTF-8 BOM(기본 `false`). */
  readonly bom?: boolean;
}

function quoteField(value: string, delimiter: string): string {
  if (value === '') return '';
  const needsQuotes = value.includes(delimiter) || value.includes('"') || /[\r\n]/.test(value);
  return needsQuotes ? `"${value.replaceAll('"', '""')}"` : value;
}

/** 시트 → CSV 문자열(순수 함수, 개행은 CRLF). */
export function sheetToCsv(sheet: Sheet, options: CsvOptions = {}): string {
  const delimiter = options.delimiter ?? ',';
  const lines = sheet.rows.map((row) => row.map((cell) => quoteField(cellText(cell.value), delimiter)).join(delimiter));
  const body = `${lines.join('\r\n')}\r\n`;
  return options.bom === true ? `\uFEFF${body}` : body;
}

/** 워크북의 모든 시트를 순서대로 CSV로 만든다(파일명 키). */
export function workbookToCsvFiles(
  sheets: readonly Sheet[],
  options: CsvOptions = {},
): Readonly<Record<string, string>> {
  const out: Record<string, string> = {};
  for (const sheet of sheets) {
    out[`${sheet.name}.csv`] = sheetToCsv(sheet, options);
  }
  return out;
}
