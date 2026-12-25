/** 문서를 모델이 읽을 글로 바꾸고 페이지로 자른다. 변경에 쓰는 위치 번호를 줄마다 붙인다. */
import type { CellValue } from '@pkpilot0026/contracts';

import type { HostDocument } from '../lib/document-host';

/** STD-01: 기본 페이지 6,000토큰, 토큰은 UTF-8 바이트 ÷ 3으로 센다. */
export const PAGE_BYTES = 6000 * 3;

export class ReadError extends Error {}

export interface ReadRequest {
  readonly sheet?: string;
  readonly range?: string;
  readonly find?: string;
  readonly cursor?: string;
}

const oneLine = (text: string): string => text.replace(/\r?\n/g, ' ⏎ ');

async function value<T>(doc: HostDocument, functionId: string, request: unknown = {}): Promise<T> {
  const result = await doc.execute(functionId, request);
  if (!result.ok) throw new ReadError(`${result.error.code}: ${result.error.message}`);
  return result.value as T;
}

function columnName(index: number): string {
  let name = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
}

function columnIndex(name: string): number {
  return [...name].reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0) - 1;
}

function cellText(cell: CellValue): string {
  if (cell.kind === 'empty') return '';
  if (cell.kind !== 'formula') return oneLine(String(cell.value));
  return `=${cell.formula.replace(/^=/, '')}${cell.result === undefined ? '' : ` → ${cellText(cell.result)}`}`;
}

async function xlsxLines(doc: HostDocument, request: ReadRequest): Promise<string[]> {
  const { sheets } = await value<{ sheets: { sheet: string }[] }>(doc, 'xlsx.sheet.list');
  const names = sheets.map((entry) => entry.sheet);
  if (request.sheet !== undefined && !names.includes(request.sheet)) {
    throw new ReadError(`시트 "${request.sheet}"가 없습니다. 시트: ${names.join(', ')}`);
  }
  const lines: string[] = [];
  for (const sheet of request.sheet === undefined ? names : [request.sheet]) {
    const view = await value<{ address: string; rows: CellValue[][] }>(doc, 'xlsx.sheet.read', {
      sheet,
      ...(request.range === undefined ? {} : { range: request.range }),
    });
    lines.push(`[시트 ${sheet}] ${view.address}`);
    const start = /^\$?([A-Z]+)\$?(\d+)/.exec(view.address);
    const firstColumn = start === null ? 0 : columnIndex(start[1]!);
    const firstRow = start === null ? 1 : Number(start[2]);
    view.rows.forEach((row, r) => {
      const cells = row.flatMap((cell, c) => {
        const text = cellText(cell);
        return text === '' ? [] : [`${columnName(firstColumn + c)}${firstRow + r}=${text}`];
      });
      if (cells.length > 0) lines.push(cells.join(' | '));
    });
  }
  return lines;
}

export interface TableView {
  readonly index: number;
  readonly rows: number;
  readonly cols: number;
  readonly cells: readonly { readonly row: number; readonly col: number; readonly coveredBy: unknown }[];
}

/** 본문 표의 모양과 셀 글자. 글자의 키는 `표:행:열`. */
export async function docxTables(doc: HostDocument): Promise<{ tables: TableView[]; texts: Map<string, string> }> {
  const { tables } = await value<{ tables: TableView[] }>(doc, 'docx.render.inspect', { include: ['tables'] });
  const texts = new Map<string, string>();
  const paragraphOf = new Map<string, number>();
  for (const group of doc.office?.groups() ?? []) {
    for (const run of doc.office!.runs(group.index)) {
      if (run.cell == null) continue;
      const key = `${run.cell.table}:${run.cell.row}:${run.cell.col}`;
      const previous = texts.get(key);
      const separator = previous === undefined || paragraphOf.get(key) === run.paragraphIndex ? '' : '\n';
      texts.set(key, `${previous ?? ''}${separator}${run.text}`);
      paragraphOf.set(key, run.paragraphIndex);
    }
  }
  return { tables, texts };
}

async function docxLines(doc: HostDocument): Promise<string[]> {
  const { paragraphs } = await value<{ paragraphs: { index: number; text: string; style: string | null }[] }>(doc, 'docx.paragraph.list');
  const lines = ['[본문 문단] P<번호>'];
  for (const p of paragraphs) lines.push(`P${p.index}${p.style === null ? '' : ` (${p.style})`}: ${oneLine(p.text)}`);

  const { tables, texts } = await docxTables(doc);
  for (const table of tables) {
    lines.push(`[표 ${table.index}] ${table.rows}행 × ${table.cols}열, r<행>c<열>은 0부터`);
    const rows = new Map<number, string[]>();
    for (const cell of table.cells) {
      if (cell.coveredBy != null) continue;
      const text = oneLine(texts.get(`${table.index}:${cell.row}:${cell.col}`) ?? '');
      rows.set(cell.row, [...(rows.get(cell.row) ?? []), `r${cell.row}c${cell.col}=${text === '' ? '(빈칸)' : text}`]);
    }
    for (const cells of rows.values()) lines.push(cells.join(' | '));
  }
  const { tokens } = await value<{ tokens: { key: string; count: number }[] }>(doc, 'docx.template.inspect');
  if (tokens.length > 0) lines.push(`[채울 칸] ${tokens.map((token) => `{{${token.key}}}×${token.count}`).join(', ')}`);
  return lines;
}

async function pptxLines(doc: HostDocument): Promise<string[]> {
  const office = doc.office!;
  const lines: string[] = [];
  for (const slide of office.slides()) {
    lines.push(`[슬라이드 ${slide.position}]`);
    for (const shape of office.shapes(slide.index)) {
      lines.push(`shapeId=${shape.shapeId} ${shape.elementKind} "${shape.name ?? ''}": ${oneLine(shape.text)}`);
    }
  }
  return lines;
}

/** UTF-8 바이트가 `limit`을 넘지 않는 글자 위치. 가능하면 줄 끝에서 자른다. */
export function pageEnd(text: string, start: number, limit = PAGE_BYTES): number {
  let bytes = 0;
  let end = start;
  let lineEnd = -1;
  while (end < text.length) {
    const code = text.codePointAt(end)!;
    bytes += code < 0x80 ? 1 : code < 0x800 ? 2 : code < 0x10000 ? 3 : 4;
    if (bytes > limit) return lineEnd > start ? lineEnd : end;
    end += code > 0xffff ? 2 : 1;
    if (code === 10) lineEnd = end;
  }
  return end;
}

export async function readDocument(doc: HostDocument, request: ReadRequest): Promise<{ text: string; nextCursor: string | null }> {
  if (doc.kind !== 'xlsx' && (request.sheet !== undefined || request.range !== undefined)) {
    throw new ReadError('sheet와 range는 XLSX에만 씁니다.');
  }
  if (request.range !== undefined && request.sheet === undefined) throw new ReadError('range를 쓰려면 sheet도 지정하세요.');
  let lines = await (doc.kind === 'xlsx' ? xlsxLines(doc, request) : doc.kind === 'docx' ? docxLines(doc) : pptxLines(doc));
  if (request.find !== undefined && request.find !== '') {
    const needle = request.find.toLowerCase();
    lines = lines.filter((line) => line.startsWith('[') || line.toLowerCase().includes(needle));
  }
  const text = lines.join('\n');
  const revision = doc.revision();
  let start = 0;
  if (request.cursor !== undefined) {
    const at = request.cursor.lastIndexOf('@');
    start = Number(request.cursor.slice(0, at));
    if (at < 1 || !Number.isInteger(start) || start < 0 || start > text.length) throw new ReadError('cursor가 올바르지 않습니다.');
    if (request.cursor.slice(at + 1) !== revision) throw new ReadError('문서가 바뀌었습니다. cursor 없이 처음부터 다시 읽으세요.');
  }
  const end = pageEnd(text, start);
  return { text: text.slice(start, end), nextCursor: end < text.length ? `${end}@${revision}` : null };
}
