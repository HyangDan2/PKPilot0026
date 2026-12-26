/** 문서를 모델이 읽을 글로 바꾸고 페이지로 자른다. 변경에 쓰는 위치 번호를 줄마다 붙인다. */
import type { CellValue, SheetDrawingAnchorView } from '@pkpilot0026/contracts';

import type { HostDocument } from '../lib/document-host';

/** STD-01: 기본 페이지 6,000토큰, 토큰은 UTF-8 바이트 ÷ 3으로 센다. */
export const PAGE_BYTES = 6000 * 3;
const LARGE_SHEET_ROW_HINT = 500;
const MAX_SUMMARY_COLS = 30;
const MAX_SUM_ROWS = 10;
const MAX_SAMPLE_TEXTS = 3;
const MAX_DISTINCT_TRACK = 64;
const MAX_CATEGORY_CARDINALITY = 30;
const MAX_GROUP_CATS = 2;
const MAX_GROUP_NUMS = 4;
const MAX_GROUP_ITEMS = 15;
const TOTAL_LABEL_RE = /^(?:(?:합계|총계|소계|계|누계)(?:$|[\s:：(\[])|(?:total|grand\s*total|subtotal|sum)\b)/i;
const AGG_FORMULA_RE = /\b(SUM|SUBTOTAL|AVERAGE|SUMIF|SUMIFS|COUNT|COUNTIF|COUNTIFS|MAX|MIN)\s*\(/i;

export class ReadError extends Error {}

export interface ReadRequest {
  readonly sheet?: string;
  readonly range?: string;
  readonly find?: string;
  readonly cursor?: string;
  readonly mode?: 'content' | 'summary';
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

function numericOf(cell: CellValue): number | null {
  if (cell.kind === 'number' && Number.isFinite(cell.value)) return cell.value;
  if (cell.kind === 'formula' && cell.result !== undefined) return numericOf(cell.result);
  return null;
}

function formatNum(n: number): string {
  return Number.isInteger(n) ? String(n) : String(Number(n.toFixed(4)));
}

function drawingLines(drawings: readonly SheetDrawingAnchorView[] | undefined): string[] {
  if (drawings === undefined || drawings.length === 0) return [];
  const lines: string[] = [];
  for (const anchor of drawings) {
    let pos = '';
    if (anchor.from !== undefined) {
      const fromAddr = `${columnName(anchor.from.col)}${anchor.from.row + 1}`;
      const toAddr = anchor.to !== undefined ? `:${columnName(anchor.to.col)}${anchor.to.row + 1}` : '';
      pos = ` @${fromAddr}${toAddr}`;
    } else if (anchor.pos !== undefined) {
      pos = ` pos=(${Math.round(anchor.pos.x / 9525)},${Math.round(anchor.pos.y / 9525)})px`;
    }
    const dim =
      anchor.ext !== undefined
        ? ` ${Math.round(anchor.ext.cx / 9525)}×${Math.round(anchor.ext.cy / 9525)}px`
        : '';
    for (const shape of anchor.shapes) {
      const part = shape.targetPartName === null ? '' : ` part=${shape.targetPartName}`;
      const mimeType = shape.rasterMimeType ?? shape.contentType;
      const mime = mimeType === null ? '' : ` ${mimeType}`;
      const size = shape.byteLength === null ? '' : ` ${shape.byteLength}B`;
      const name = shape.name === null || shape.name === '' ? '' : ` "${oneLine(shape.name)}"`;
      lines.push(`${shape.kind}${name}${pos}${dim}${part}${mime}${size}`);
    }
  }
  return lines.length === 0 ? [] : ['[이미지/도형]', ...lines];
}

function summarizeSheet(
  sheet: string,
  view: { address: string; rows: CellValue[][]; drawings?: SheetDrawingAnchorView[] },
): string[] {
  const start = /^\$?([A-Z]+)\$?(\d+)/.exec(view.address);
  const firstColumn = start === null ? 0 : columnIndex(start[1]!);
  const firstRow = start === null ? 1 : Number(start[2]);
  const rowCount = view.rows.length;
  const colCount = view.rows.reduce((max, row) => Math.max(max, row.length), 0);

  let nonEmptyCells = 0;
  let formulaCells = 0;
  let missingFormulaResults = 0;
  let headerRowIndex = -1;
  const sumRows: { rowNumber: number; text: string }[] = [];

  for (let r = 0; r < rowCount; r += 1) {
    const row = view.rows[r] ?? [];
    let rowHasValue = false;
    let isSumRow = false;
    for (let c = 0; c < row.length; c += 1) {
      const cell = row[c]!;
      if (cell.kind === 'empty') continue;
      rowHasValue = true;
      nonEmptyCells += 1;
      if (cell.kind === 'formula') {
        formulaCells += 1;
        if (cell.result === undefined) missingFormulaResults += 1;
        if (AGG_FORMULA_RE.test(cell.formula)) isSumRow = true;
      } else if (cell.kind === 'string' && c < 3 && TOTAL_LABEL_RE.test(cell.value.trim())) {
        isSumRow = true;
      }
    }
    if (headerRowIndex === -1 && rowHasValue) headerRowIndex = r;
    if (isSumRow && sumRows.length < MAX_SUM_ROWS) {
      const cells = row.flatMap((cell, c) => {
        const text = cellText(cell);
        return text === '' ? [] : [`${columnName(firstColumn + c)}${firstRow + r}=${text}`];
      });
      if (cells.length > 0) sumRows.push({ rowNumber: firstRow + r, text: cells.slice(0, 12).join(' | ') });
    }
  }

  const totalCells = rowCount * colCount;
  const lines: string[] = [
    `[시트 ${sheet}] ${view.address} (${rowCount}행 × ${colCount}열, 총 ${totalCells}셀, 값 ${nonEmptyCells}개, 빈칸 ${totalCells - nonEmptyCells}개, 수식 ${formulaCells}개${missingFormulaResults > 0 ? `(캐시 결과 없음 ${missingFormulaResults}개)` : ''})`,
  ];

  const headerRow = headerRowIndex >= 0 ? (view.rows[headerRowIndex] ?? []) : [];
  if (headerRowIndex >= 0) {
    const headers = headerRow.slice(0, MAX_SUMMARY_COLS).flatMap((cell, c) => {
      const text = cellText(cell);
      return text === '' ? [] : [`${columnName(firstColumn + c)}=${text}`];
    });
    if (headers.length > 0) lines.push(`머리글(${firstRow + headerRowIndex}행): ${headers.join(' | ')}`);
  }

  const dataStart = headerRowIndex >= 0 ? headerRowIndex + 1 : 0;
  const sumRowSet = new Set(sumRows.map((entry) => entry.rowNumber));
  const summaryCols = Math.min(colCount, MAX_SUMMARY_COLS);

  const numCounts = new Int32Array(summaryCols);
  const sums = new Float64Array(summaryCols);
  const mins = new Float64Array(summaryCols).fill(Number.POSITIVE_INFINITY);
  const maxs = new Float64Array(summaryCols).fill(Number.NEGATIVE_INFINITY);
  const empties = new Int32Array(summaryCols);
  const textCounts = new Int32Array(summaryCols);
  const samples: string[][] = Array.from({ length: summaryCols }, () => []);
  const seenSamples: Set<string>[] = Array.from({ length: summaryCols }, () => new Set<string>());
  const distinctCounts: (Map<string, number> | null)[] = Array.from({ length: summaryCols }, () => new Map<string, number>());

  let dataRows = 0;
  for (let r = dataStart; r < rowCount; r += 1) {
    if (sumRowSet.has(firstRow + r)) continue;
    dataRows += 1;
    const row = view.rows[r];
    for (let c = 0; c < summaryCols; c += 1) {
      const cell = row?.[c];
      if (cell === undefined || cell.kind === 'empty') {
        empties[c] = (empties[c] ?? 0) + 1;
        continue;
      }
      const num = numericOf(cell);
      if (num !== null) {
        numCounts[c] = (numCounts[c] ?? 0) + 1;
        sums[c] = (sums[c] ?? 0) + num;
        if (num < mins[c]!) mins[c] = num;
        if (num > maxs[c]!) maxs[c] = num;
      } else {
        const text = cellText(cell).trim();
        if (text !== '') {
          textCounts[c] = (textCounts[c] ?? 0) + 1;
          const colSamples = samples[c]!;
          if (colSamples.length < MAX_SAMPLE_TEXTS && !seenSamples[c]!.has(text)) {
            seenSamples[c]!.add(text);
            colSamples.push(text.slice(0, 40));
          }
          const distinct = distinctCounts[c];
          if (distinct !== null && distinct !== undefined) {
            const prev = distinct.get(text);
            if (prev !== undefined) {
              distinct.set(text, prev + 1);
            } else if (distinct.size < MAX_DISTINCT_TRACK) {
              distinct.set(text, 1);
            } else {
              distinctCounts[c] = null;
            }
          }
        }
      }
    }
  }

  const colPrefixes: string[] = [];
  const colStats: string[] = [];
  const categoryCols: number[] = [];
  const numericCols: number[] = [];

  for (let c = 0; c < summaryCols; c += 1) {
    const colLabel = columnName(firstColumn + c);
    const header = headerRow[c] !== undefined ? cellText(headerRow[c]!).slice(0, 24) : '';
    const prefix = header === '' ? colLabel : `${colLabel}(${header})`;
    colPrefixes.push(prefix);
    const nCount = numCounts[c]!;
    const empty = empties[c]!;
    if (nCount > 0) {
      if (numericCols.length < MAX_GROUP_NUMS) numericCols.push(c);
      colStats.push(`${prefix}: 숫자 ${nCount}개, 합계=${formatNum(sums[c]!)}, 평균=${formatNum(sums[c]! / nCount)}, 최소=${formatNum(mins[c]!)}, 최대=${formatNum(maxs[c]!)}, 빈칸=${empty}`);
    } else if (samples[c]!.length > 0) {
      const distinct = distinctCounts[c];
      const distinctTag = distinct !== null && distinct !== undefined ? `, 고유=${distinct.size}개` : '';
      colStats.push(`${prefix}: 텍스트 예=[${samples[c]!.join(', ')}]${distinctTag}, 빈칸=${empty}`);
      if (
        categoryCols.length < MAX_GROUP_CATS &&
        distinct !== null &&
        distinct !== undefined &&
        distinct.size >= 2 &&
        distinct.size <= MAX_CATEGORY_CARDINALITY &&
        (dataRows > distinct.size || distinct.size <= 10)
      ) {
        categoryCols.push(c);
      }
    }
  }
  if (colStats.length > 0) {
    lines.push('열 요약(합계행 제외):');
    for (const stat of colStats) lines.push(`  - ${stat}`);
  }
  if (colCount > MAX_SUMMARY_COLS) lines.push(`  - (${colCount - MAX_SUMMARY_COLS}개 열 생략)`);

  if (categoryCols.length > 0 && numericCols.length > 0) {
    for (const catCol of categoryCols) {
      const groups = new Map<string, { count: number; sums: Float64Array }>();
      for (let r = dataStart; r < rowCount; r += 1) {
        if (sumRowSet.has(firstRow + r)) continue;
        const row = view.rows[r];
        const catCell = row?.[catCol];
        if (catCell === undefined || catCell.kind === 'empty') continue;
        const key = cellText(catCell).trim();
        if (key === '') continue;
        let bucket = groups.get(key);
        if (bucket === undefined) {
          bucket = { count: 0, sums: new Float64Array(numericCols.length) };
          groups.set(key, bucket);
        }
        bucket.count += 1;
        for (let i = 0; i < numericCols.length; i += 1) {
          const valCell = row?.[numericCols[i]!];
          if (valCell === undefined || valCell.kind === 'empty') continue;
          const num = numericOf(valCell);
          if (num !== null) bucket.sums[i] = (bucket.sums[i] ?? 0) + num;
        }
      }
      if (groups.size > 0) {
        const sorted = [...groups.entries()].sort((a, b) => (b[1].sums[0]! - a[1].sums[0]!) || (b[1].count - a[1].count));
        lines.push(`범주별 집계 — ${colPrefixes[catCol]} (고유 ${groups.size}개):`);
        for (const [key, bucket] of sorted.slice(0, MAX_GROUP_ITEMS)) {
          const metrics = numericCols.map((numCol, i) => `${colPrefixes[numCol]}=${formatNum(bucket.sums[i]!)}`).join(', ');
          lines.push(`  - ${key.slice(0, 40)} (${bucket.count}건): ${metrics}`);
        }
        if (sorted.length > MAX_GROUP_ITEMS) {
          lines.push(`  - (외 ${sorted.length - MAX_GROUP_ITEMS}개 범주 생략)`);
        }
      }
    }
  }

  if (sumRows.length > 0) {
    lines.push('감지된 합계/집계 행:');
    for (const entry of sumRows) lines.push(`  - ${entry.rowNumber}행: ${entry.text}`);
  }

  lines.push(...drawingLines(view.drawings));
  return lines;
}

async function xlsxLines(doc: HostDocument, request: ReadRequest): Promise<string[]> {
  const { sheets } = await value<{ sheets: { sheet: string }[] }>(doc, 'xlsx.sheet.list');
  const names = sheets.map((entry) => entry.sheet);
  if (request.sheet !== undefined && !names.includes(request.sheet)) {
    throw new ReadError(`시트 "${request.sheet}"가 없습니다. 시트: ${names.join(', ')}`);
  }
  const lines: string[] = [];
  for (const sheet of request.sheet === undefined ? names : [request.sheet]) {
    const view = await value<{ address: string; rows: CellValue[][]; drawings?: SheetDrawingAnchorView[] }>(doc, 'xlsx.sheet.read', {
      sheet,
      ...(request.range === undefined ? {} : { range: request.range }),
    });
    if (request.mode === 'summary') {
      lines.push(...summarizeSheet(sheet, view));
      continue;
    }
    const colCount = view.rows.reduce((max, row) => Math.max(max, row.length), 0);
    lines.push(`[시트 ${sheet}] ${view.address}`);
    if (view.rows.length > LARGE_SHEET_ROW_HINT && request.range === undefined && (request.find === undefined || request.find === '')) {
      lines.push(`[요약 힌트] 큰 시트(${view.rows.length}행 × ${colCount}열). mode="summary"로 집계를 보거나 range="A1:..."로 좁히세요.`);
    }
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
    lines.push(...drawingLines(view.drawings));
  }
  return lines;
}

export interface TableCellView {
  readonly row: number;
  readonly col: number;
  readonly gridSpan?: number;
  readonly rowSpan?: number;
  readonly vMerge?: 'restart' | 'continue' | null;
  readonly hMerge?: boolean;
  readonly coveredBy: { readonly row: number; readonly col: number } | null;
}

export interface TableView {
  readonly index: number;
  readonly rows: number;
  readonly cols: number;
  readonly cells: readonly TableCellView[];
}

export interface ResolvedCellSpan {
  readonly rowSpan: number;
  readonly colSpan: number;
  readonly coveredBy: { readonly row: number; readonly col: number } | null;
}

export function resolveDocxTableSpans(table: TableView): Map<string, ResolvedCellSpan> {
  const byRow = new Map<number, TableCellView[]>();
  for (const cell of table.cells) {
    const list = byRow.get(cell.row);
    if (list === undefined) byRow.set(cell.row, [cell]);
    else list.push(cell);
  }
  const activeVOrigin = new Map<number, { row: number; col: number; key: string }>();
  const rowSpans = new Map<string, number>();
  const colSpans = new Map<string, number>();
  const coveredMap = new Map<string, { row: number; col: number } | null>();

  const sortedRows = [...byRow.keys()].sort((a, b) => a - b);
  for (const r of sortedRows) {
    const rowCells = [...(byRow.get(r) ?? [])].sort((a, b) => a.col - b.col);
    let gridCol = 0;
    let prevOrigin: { row: number; col: number } | null = null;
    for (const cell of rowCells) {
      const key = `${cell.row}:${cell.col}`;
      const colSpan = Math.max(1, cell.gridSpan ?? 1);
      colSpans.set(key, colSpan);
      if (cell.vMerge === 'continue') {
        const vOrigin = activeVOrigin.get(gridCol) ?? (cell.coveredBy ?? { row: Math.max(0, cell.row - 1), col: cell.col });
        coveredMap.set(key, { row: vOrigin.row, col: vOrigin.col });
        const originKey = `${vOrigin.row}:${vOrigin.col}`;
        rowSpans.set(originKey, (rowSpans.get(originKey) ?? 1) + 1);
      } else if (cell.hMerge === true) {
        const hOrigin = prevOrigin ?? cell.coveredBy ?? { row: cell.row, col: Math.max(0, cell.col - 1) };
        coveredMap.set(key, { row: hOrigin.row, col: hOrigin.col });
      } else if (cell.coveredBy != null) {
        coveredMap.set(key, { row: cell.coveredBy.row, col: cell.coveredBy.col });
      } else {
        coveredMap.set(key, null);
        rowSpans.set(key, Math.max(1, cell.rowSpan ?? 1));
        prevOrigin = { row: cell.row, col: cell.col };
        for (let offset = 0; offset < colSpan; offset += 1) {
          activeVOrigin.set(gridCol + offset, { row: cell.row, col: cell.col, key });
        }
      }
      gridCol += colSpan;
    }
  }

  const out = new Map<string, ResolvedCellSpan>();
  for (const cell of table.cells) {
    const key = `${cell.row}:${cell.col}`;
    out.set(key, {
      rowSpan: rowSpans.get(key) ?? 1,
      colSpan: colSpans.get(key) ?? 1,
      coveredBy: coveredMap.get(key) ?? null,
    });
  }
  return out;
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

function mediaSummaryLines(doc: HostDocument): string[] {
  const media = doc.office?.inventory.parts.filter((part) => /\/media\//.test(part.partName)) ?? [];
  if (media.length === 0) return [];
  return [
    `[이미지/미디어] ${media.length}개`,
    ...media.map((part) => `  - ${part.partName} (${part.bytes}B)`),
  ];
}

async function docxLines(doc: HostDocument, mode: ReadRequest['mode']): Promise<string[]> {
  const { paragraphs } = await value<{ paragraphs: { index: number; text: string; style: string | null }[] }>(doc, 'docx.paragraph.list');
  const { tables, texts } = await docxTables(doc);
  const { tokens } = await value<{ tokens: { key: string; count: number }[] }>(doc, 'docx.template.inspect');
  if (mode === 'summary') {
    const lines = [
      `[DOCX 요약] 문단 ${paragraphs.length}개, 표 ${tables.length}개, 채울 칸 ${tokens.length}개`,
    ];
    const outline = paragraphs.filter((p) => p.text.trim() !== '' && (p.style !== null || p.index < 5)).slice(0, 30);
    if (outline.length > 0) {
      lines.push('[문단 개요]');
      for (const p of outline) {
        lines.push(`  P${p.index}${p.style === null ? '' : ` (${p.style})`}: ${oneLine(p.text).slice(0, 120)}`);
      }
    }
    for (const table of tables) lines.push(`[표 ${table.index}] ${table.rows}행 × ${table.cols}열`);
    if (tokens.length > 0) lines.push(`[채울 칸] ${tokens.map((token) => `{{${token.key}}}×${token.count}`).join(', ')}`);
    lines.push(...mediaSummaryLines(doc));
    return lines;
  }

  const lines = ['[본문 문단] P<번호>'];
  for (const p of paragraphs) lines.push(`P${p.index}${p.style === null ? '' : ` (${p.style})`}: ${oneLine(p.text)}`);

  for (const table of tables) {
    lines.push(`[표 ${table.index}] ${table.rows}행 × ${table.cols}열, r<행>c<열>은 0부터`);
    const spans = resolveDocxTableSpans(table);
    const rows = new Map<number, string[]>();
    for (const cell of table.cells) {
      const span = spans.get(`${cell.row}:${cell.col}`);
      if (span?.coveredBy != null) {
        rows.set(cell.row, [
          ...(rows.get(cell.row) ?? []),
          `r${cell.row}c${cell.col}[병합됨←r${span.coveredBy.row}c${span.coveredBy.col}]`,
        ]);
        continue;
      }
      const rowSpan = span?.rowSpan ?? 1;
      const colSpan = span?.colSpan ?? 1;
      const spanTag = rowSpan > 1 || colSpan > 1 ? `[병합 ${rowSpan}×${colSpan}]` : '';
      const text = oneLine(texts.get(`${table.index}:${cell.row}:${cell.col}`) ?? '');
      rows.set(cell.row, [
        ...(rows.get(cell.row) ?? []),
        `r${cell.row}c${cell.col}${spanTag}=${text === '' ? '(빈칸)' : text}`,
      ]);
    }
    for (const cells of rows.values()) lines.push(cells.join(' | '));
  }
  if (tokens.length > 0) lines.push(`[채울 칸] ${tokens.map((token) => `{{${token.key}}}×${token.count}`).join(', ')}`);
  lines.push(...mediaSummaryLines(doc));
  return lines;
}

async function pptxLines(doc: HostDocument, mode: ReadRequest['mode']): Promise<string[]> {
  const office = doc.office!;
  const slides = office.slides();
  const tokenResult = await doc.execute('pptx.template.inspect', {});
  const tokens = tokenResult.ok ? ((tokenResult.value as { tokens?: { key: string; count: number }[] }).tokens ?? []) : [];
  if (mode === 'summary') {
    const lines = [`[PPTX 요약] 슬라이드 ${slides.length}장`];
    for (const slide of slides) {
      const shapes = office.shapes(slide.index);
      const pictures = shapes.filter((shape) => shape.elementKind === 'picture').length;
      const tables = shapes.filter((shape) => shape.table !== null);
      const title = shapes.map((shape) => oneLine(shape.text).trim()).find((text) => text !== '') ?? '';
      const extra = [
        `도형 ${shapes.length}개`,
        ...(pictures > 0 ? [`그림 ${pictures}개`] : []),
        ...(tables.length > 0 ? [`표 ${tables.map((t) => `${t.table!.rows}×${t.table!.cols}`).join(',')}`] : []),
      ].join(', ');
      lines.push(`[슬라이드 ${slide.position}] ${extra}${title === '' ? '' : ` — ${title.slice(0, 80)}`}`);
    }
    if (tokens.length > 0) lines.push(`[채울 칸] ${tokens.map((token) => `{{${token.key}}}×${token.count}`).join(', ')}`);
    lines.push(...mediaSummaryLines(doc));
    return lines;
  }
  const refByShape = new Map<string, string>();
  for (const obj of office.objects()) {
    if (obj.ref === undefined) continue;
    const loc = obj.object.locator as { slideIndex?: unknown; shapeId?: unknown };
    if (typeof loc.slideIndex === 'number' && typeof loc.shapeId === 'string') {
      refByShape.set(`${loc.slideIndex}:${loc.shapeId}`, obj.ref);
    }
  }
  const lines: string[] = [];
  for (const slide of slides) {
    lines.push(`[슬라이드 ${slide.position}]`);
    const slideRuns = office.runs(slide.index);
    const shapes = office.shapes(slide.index);
    const hasTables = shapes.some((shape) => shape.table !== null);
    const pptxTableCellsByShape = new Map<string, Map<string, TableCellView>>();
    if (hasTables) {
      const inspectRes = await doc.execute('pptx.render.inspect', {
        slideIndex: slide.position,
        include: ['table'],
      });
      if (inspectRes.ok) {
        const inspectVal = inspectRes.value as {
          slides?: Array<{
            shapes?: Array<{
              shapeId?: string;
              table?: { cells?: TableCellView[] } | null;
            }>;
          }>;
        };
        for (const inspectedShape of inspectVal.slides?.[0]?.shapes ?? []) {
          if (inspectedShape.shapeId === undefined || inspectedShape.table?.cells === undefined) continue;
          const map = new Map<string, TableCellView>();
          for (const cell of inspectedShape.table.cells) {
            map.set(`${cell.row}:${cell.col}`, cell);
          }
          pptxTableCellsByShape.set(inspectedShape.shapeId, map);
        }
      }
    }
    for (const shape of shapes) {
      const tableTag = shape.table === null ? '' : ` 표(${shape.table.rows}×${shape.table.cols})`;
      const ref = refByShape.get(`${slide.position}:${shape.shapeId}`);
      const refTag = ref === undefined ? '' : ` ref=${ref}`;
      lines.push(`shapeId=${shape.shapeId}${refTag} ${shape.elementKind}${tableTag} "${shape.name ?? ''}": ${oneLine(shape.text)}`);
      if (shape.table !== null) {
        const cellTexts = new Map<string, string>();
        for (const run of slideRuns) {
          if (run.shapeId !== shape.shapeId || run.cell == null) continue;
          const key = `${run.cell.row}:${run.cell.col}`;
          cellTexts.set(key, `${cellTexts.get(key) ?? ''}${run.text}`);
        }
        const metaMap = pptxTableCellsByShape.get(shape.shapeId);
        for (let r = 0; r < shape.table.rows; r += 1) {
          const rowCells: string[] = [];
          for (let c = 0; c < shape.table.cols; c += 1) {
            const meta = metaMap?.get(`${r}:${c}`);
            if (meta?.coveredBy != null) {
              rowCells.push(`r${r}c${c}[병합됨←r${meta.coveredBy.row}c${meta.coveredBy.col}]`);
              continue;
            }
            const rowSpan = Math.max(1, meta?.rowSpan ?? 1);
            const colSpan = Math.max(1, meta?.gridSpan ?? 1);
            const spanTag = rowSpan > 1 || colSpan > 1 ? `[병합 ${rowSpan}×${colSpan}]` : '';
            const cellStr = oneLine(cellTexts.get(`${r}:${c}`) ?? '');
            rowCells.push(`r${r}c${c}${spanTag}=${cellStr === '' ? '(빈칸)' : cellStr}`);
          }
          lines.push(`  ${rowCells.join(' | ')}`);
        }
      }
    }
  }
  if (tokens.length > 0) lines.push(`[채울 칸] ${tokens.map((token) => `{{${token.key}}}×${token.count}`).join(', ')}`);
  lines.push(...mediaSummaryLines(doc));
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
  let lines = await (doc.kind === 'xlsx' ? xlsxLines(doc, request) : doc.kind === 'docx' ? docxLines(doc, request.mode) : pptxLines(doc, request.mode));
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
