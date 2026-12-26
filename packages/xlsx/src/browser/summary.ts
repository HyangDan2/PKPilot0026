/**
 * Native single-pass streaming sheet summary (`summarizeSheetNative`).
 *
 * Scans `sheet.rows` in a single cache-friendly pass with zero intermediate
 * cell-copy allocations:
 * - Sheet dimensions & cell/formula counts
 * - Header row detection
 * - Unicode-safe total/subtotal row detection (Korean + English + aggregate formulas)
 * - Per-column numeric aggregates strictly excluding detected total/subtotal rows
 * - Low-cardinality category/group breakdowns paired with numeric columns
 *
 * 100% browser-compatible (zero Node.js imports, zero network calls).
 */
import { columnLabel } from '../address.js';
import { isFormula } from '../model.js';
import type { Cell, CellValue, Sheet } from '../model.js';

const DEFAULT_MAX_COLS = 30;
const DEFAULT_MAX_SUM_ROWS = 10;
const DEFAULT_MAX_CATEGORIES = 30;
const MAX_SAMPLE_TEXTS = 3;
const MAX_CATEGORY_COLS_OUTPUT = 4;
const MAX_NUMERIC_COLS_PER_CATEGORY = 6;

/**
 * Unicode-safe total/subtotal label detector.
 *
 * Matches:
 * - Korean: 합계, 총계, 소계, 계, 누계 at start (with word/punctuation boundary so
 *   words like 계정/계획/계산서 are NOT falsely matched), or 합계/총계/소계/누계 at end
 * - English: total, grand total, subtotal, sub-total, sum (word-bounded)
 */
const TOTAL_LABEL_RE =
  /^(?:(?:합계|총계|소계|계|누계)(?:$|[\s:：(\[])|(?:total|grand\s*total|sub[-\s]?total|sum)\b)|(?:^|[\s(\[])(?:합계|총계|소계|누계)$/iu;

const AGG_FORMULA_RE =
  /\b(SUM|SUBTOTAL|AVERAGE|SUMIF|SUMIFS|AVERAGEIF|AVERAGEIFS|COUNT|COUNTIF|COUNTIFS|MAX|MIN)\s*\(/i;

export interface NativeSheetSummaryOptions {
  /** Maximum number of columns to aggregate (default: 30). */
  readonly maxCols?: number;
  /** Maximum number of detected total/subtotal row entries to retain (default: 10). */
  readonly maxSumRows?: number;
  /** Maximum distinct cardinality for category/group breakdowns (default: 30). */
  readonly maxCategories?: number;
}

export interface NativeTotalRowSummary {
  /** 0-based row index in `sheet.rows`. */
  readonly rowIndex: number;
  /** 1-based Excel row number. */
  readonly rowNumber: number;
  /** Representative label found in the row (if any). */
  readonly label: string;
  /** Detection reason. */
  readonly reason: 'label' | 'formula' | 'both';
}

export interface NativeColumnSummary {
  readonly colIndex: number;
  readonly colLetter: string;
  readonly header: string;
  readonly kind: 'numeric' | 'text' | 'empty';
  /** Number of numeric data cells (excluding header and total/subtotal rows). */
  readonly count: number;
  readonly sum: number;
  readonly avg: number | null;
  readonly min: number | null;
  readonly max: number | null;
  /** Number of empty data cells in this column (excluding header and total/subtotal rows). */
  readonly empty: number;
  /** Number of non-empty text data cells. */
  readonly textCount: number;
  /** Distinct text count if cardinality stayed within tracking cap; otherwise `null`. */
  readonly distinctCount: number | null;
  readonly samples: readonly string[];
}

export interface NativeCategoryNumericSum {
  readonly colIndex: number;
  readonly colLetter: string;
  readonly header: string;
  readonly sum: number;
}

export interface NativeCategoryGroup {
  readonly key: string;
  readonly count: number;
  /** Numeric sums keyed by column header (or column letter when header is empty). */
  readonly sums: Readonly<Record<string, number>>;
  readonly sumsByCol: readonly NativeCategoryNumericSum[];
}

export interface NativeCategoryBreakdown {
  readonly colIndex: number;
  readonly colLetter: string;
  readonly header: string;
  readonly distinctCount: number;
  readonly groups: readonly NativeCategoryGroup[];
}

export interface NativeSheetSummary {
  readonly sheetName: string;
  readonly rowCount: number;
  readonly colCount: number;
  readonly totalCells: number;
  readonly nonEmptyCells: number;
  readonly emptyCells: number;
  readonly formulaCells: number;
  readonly missingFormulaResults: number;
  /** 0-based header row index, or `-1` if the sheet has no non-empty rows. */
  readonly headerRowIndex: number;
  readonly headers: readonly string[];
  /** Number of data rows (excluding header row and detected total/subtotal rows). */
  readonly dataRowCount: number;
  readonly totalRowCount: number;
  readonly totalRows: readonly NativeTotalRowSummary[];
  readonly columns: readonly NativeColumnSummary[];
  readonly categories: readonly NativeCategoryBreakdown[];
}

interface CategoryEntry {
  count: number;
  colSums: Float64Array;
}

function numericOfValue(value: CellValue): number | null {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  if (isFormula(value)) {
    return typeof value.result === 'number' && Number.isFinite(value.result) ? value.result : null;
  }
  return null;
}

function textOfValue(value: CellValue): string {
  if (value === null) return '';
  if (isFormula(value)) {
    if (value.result === undefined || value.result === null) return '';
    return String(value.result);
  }
  return String(value);
}

function isEmptyCell(cell: Cell | undefined): boolean {
  if (cell === undefined) return true;
  const value = cell.value;
  if (value === null) return true;
  if (typeof value === 'string') return value.length === 0;
  return false;
}

/**
 * Computes a structured summary of `sheet` in a single pass over `sheet.rows`.
 * Zero intermediate cell-copy allocations; typed-array accumulators for numeric stats.
 */
export function summarizeSheetNative(
  sheet: Sheet,
  options: NativeSheetSummaryOptions = {},
): NativeSheetSummary {
  const maxCols = Math.max(1, Math.trunc(options.maxCols ?? DEFAULT_MAX_COLS));
  const maxSumRows = Math.max(0, Math.trunc(options.maxSumRows ?? DEFAULT_MAX_SUM_ROWS));
  const maxCategories = Math.max(1, Math.trunc(options.maxCategories ?? DEFAULT_MAX_CATEGORIES));

  const rows = sheet.rows;
  const rowCount = rows.length;

  let colCount = 0;
  let nonEmptyCells = 0;
  let formulaCells = 0;
  let missingFormulaResults = 0;
  let headerRowIndex = -1;
  let dataRowCount = 0;
  let totalRowCount = 0;

  const headers: string[] = new Array<string>(maxCols).fill('');
  const totalRows: NativeTotalRowSummary[] = [];

  // Pre-allocated typed-array accumulators (bounded by maxCols)
  const numCounts = new Int32Array(maxCols);
  const sums = new Float64Array(maxCols);
  const mins = new Float64Array(maxCols);
  mins.fill(Number.POSITIVE_INFINITY);
  const maxs = new Float64Array(maxCols);
  maxs.fill(Number.NEGATIVE_INFINITY);
  const textCounts = new Int32Array(maxCols);
  const nonEmptyDataCounts = new Int32Array(maxCols);

  const samples: string[][] = Array.from({ length: maxCols }, () => []);
  const seenSamples: Set<string>[] = Array.from({ length: maxCols }, () => new Set<string>());

  // Per-column category tracker: dropped to `null` as soon as cardinality > maxCategories
  // or the column turns out to contain numeric values.
  const categoryMaps: (Map<string, CategoryEntry> | null)[] = Array.from(
    { length: maxCols },
    () => new Map<string, CategoryEntry>(),
  );

  // Reusable per-row scratch buffers (zero allocations inside the row loop)
  const rowNumValues = new Float64Array(maxCols);
  const rowNumCols = new Int32Array(maxCols);
  const rowTextKeys: (string | null)[] = new Array<string | null>(maxCols).fill(null);

  for (let r = 0; r < rowCount; r += 1) {
    const row = rows[r];
    if (row === undefined) continue;
    const rowLen = row.length;
    if (rowLen > colCount) colCount = rowLen;

    let rowHasValue = false;
    let hasTotalLabel = false;
    let hasAggFormula = false;
    let totalLabelText = '';
    let rowNumLen = 0;
    const scanCols = rowLen < maxCols ? rowLen : maxCols;

    // Single inner scan of the row: counts, total-row detection, and scratch extraction
    for (let c = 0; c < rowLen; c += 1) {
      const cell = row[c];
      if (isEmptyCell(cell)) {
        if (c < scanCols) rowTextKeys[c] = null;
        continue;
      }
      rowHasValue = true;
      nonEmptyCells += 1;

      const val = cell!.value;
      if (isFormula(val)) {
        formulaCells += 1;
        if (val.result === undefined) missingFormulaResults += 1;
        if (AGG_FORMULA_RE.test(val.formula)) {
          hasAggFormula = true;
        }
      } else if (typeof val === 'string' && c < 3 && !hasTotalLabel) {
        const trimmed = val.trim();
        if (trimmed.length > 0 && TOTAL_LABEL_RE.test(trimmed)) {
          hasTotalLabel = true;
          totalLabelText = trimmed;
        }
      }

      if (c < scanCols) {
        const num = numericOfValue(val);
        if (num !== null) {
          rowNumValues[rowNumLen] = num;
          rowNumCols[rowNumLen] = c;
          rowNumLen += 1;
          rowTextKeys[c] = null;
        } else {
          const text = textOfValue(val).trim();
          rowTextKeys[c] = text.length > 0 ? text : null;
        }
      }
    }

    if (!rowHasValue) {
      // Blank row after header still counts as empty cells for data rows?
      // Only count non-header, non-total rows within the sheet.
      if (headerRowIndex !== -1) {
        dataRowCount += 1;
      }
      continue;
    }

    // First non-empty row is the header row
    if (headerRowIndex === -1) {
      headerRowIndex = r;
      for (let c = 0; c < scanCols; c += 1) {
        const cell = row[c];
        headers[c] = cell === undefined ? '' : textOfValue(cell.value).trim();
      }
      continue;
    }

    // Total / subtotal row: record and strictly exclude from aggregates & categories
    if (hasTotalLabel || hasAggFormula) {
      totalRowCount += 1;
      if (totalRows.length < maxSumRows) {
        const reason: NativeTotalRowSummary['reason'] =
          hasTotalLabel && hasAggFormula ? 'both' : hasTotalLabel ? 'label' : 'formula';
        let label = totalLabelText;
        if (label === '') {
          for (let c = 0; c < scanCols && c < 3; c += 1) {
            const candidate = rowTextKeys[c];
            if (candidate !== null && candidate !== undefined) {
              label = candidate;
              break;
            }
          }
        }
        totalRows.push({
          rowIndex: r,
          rowNumber: r + 1,
          label,
          reason,
        });
      }
      continue;
    }

    // Data row: update column accumulators and category breakdowns
    dataRowCount += 1;

    // 1) Update numeric accumulators from compact rowNumCols list
    for (let i = 0; i < rowNumLen; i += 1) {
      const c = rowNumCols[i]!;
      const num = rowNumValues[i]!;
      numCounts[c] = numCounts[c]! + 1;
      nonEmptyDataCounts[c] = nonEmptyDataCounts[c]! + 1;
      sums[c] = sums[c]! + num;
      if (num < mins[c]!) mins[c] = num;
      if (num > maxs[c]!) maxs[c] = num;
      // Numeric columns are not text category columns
      if (categoryMaps[c] !== null) categoryMaps[c] = null;
    }

    // 2) Update text accumulators & category breakdowns
    for (let c = 0; c < scanCols; c += 1) {
      const text = rowTextKeys[c];
      if (text === null || text === undefined) continue;
      textCounts[c] = textCounts[c]! + 1;
      nonEmptyDataCounts[c] = nonEmptyDataCounts[c]! + 1;

      const colSamples = samples[c]!;
      if (colSamples.length < MAX_SAMPLE_TEXTS && !seenSamples[c]!.has(text)) {
        seenSamples[c]!.add(text);
        colSamples.push(text.length > 40 ? text.slice(0, 40) : text);
      }

      const catMap = categoryMaps[c];
      if (catMap !== null && catMap !== undefined) {
        let entry = catMap.get(text);
        if (entry === undefined) {
          if (catMap.size >= maxCategories) {
            categoryMaps[c] = null;
            continue;
          }
          entry = { count: 0, colSums: new Float64Array(maxCols) };
          catMap.set(text, entry);
        }
        entry.count += 1;
        for (let i = 0; i < rowNumLen; i += 1) {
          const nc = rowNumCols[i]!;
          entry.colSums[nc] = entry.colSums[nc]! + rowNumValues[i]!;
        }
      }
    }
  }

  const totalCells = rowCount * colCount;
  const emptyCells = totalCells - nonEmptyCells;
  const summaryCols = colCount < maxCols ? colCount : maxCols;
  const trimmedHeaders = headers.slice(0, summaryCols);

  const columns: NativeColumnSummary[] = [];
  const numericColIndices: number[] = [];
  const categoryColIndices: number[] = [];

  for (let c = 0; c < summaryCols; c += 1) {
    const colLetter = columnLabel(c);
    const header = trimmedHeaders[c] ?? '';
    const nCount = numCounts[c]!;
    const tCount = textCounts[c]!;
    const empty = Math.max(0, dataRowCount - nonEmptyDataCounts[c]!);
    const catMap = categoryMaps[c];
    const distinctCount = catMap !== null && catMap !== undefined ? catMap.size : null;

    if (nCount > 0) {
      if (numericColIndices.length < MAX_NUMERIC_COLS_PER_CATEGORY) {
        numericColIndices.push(c);
      }
      columns.push({
        colIndex: c,
        colLetter,
        header,
        kind: 'numeric',
        count: nCount,
        sum: sums[c]!,
        avg: sums[c]! / nCount,
        min: mins[c]!,
        max: maxs[c]!,
        empty,
        textCount: tCount,
        distinctCount: null,
        samples: samples[c]!,
      });
    } else if (tCount > 0) {
      if (
        categoryColIndices.length < MAX_CATEGORY_COLS_OUTPUT &&
        catMap !== null &&
        catMap !== undefined &&
        catMap.size >= 1 &&
        catMap.size <= maxCategories &&
        (dataRowCount > catMap.size || catMap.size <= 10)
      ) {
        categoryColIndices.push(c);
      }
      columns.push({
        colIndex: c,
        colLetter,
        header,
        kind: 'text',
        count: 0,
        sum: 0,
        avg: null,
        min: null,
        max: null,
        empty,
        textCount: tCount,
        distinctCount,
        samples: samples[c]!,
      });
    } else {
      columns.push({
        colIndex: c,
        colLetter,
        header,
        kind: 'empty',
        count: 0,
        sum: 0,
        avg: null,
        min: null,
        max: null,
        empty,
        textCount: 0,
        distinctCount: 0,
        samples: [],
      });
    }
  }

  const categories: NativeCategoryBreakdown[] = [];
  if (categoryColIndices.length > 0 && numericColIndices.length > 0) {
    const primaryNumCol = numericColIndices[0]!;
    for (const catCol of categoryColIndices) {
      const catMap = categoryMaps[catCol];
      if (catMap === null || catMap === undefined) continue;

      const sortedEntries = [...catMap.entries()].sort((a, b) => {
        const sumDiff = b[1].colSums[primaryNumCol]! - a[1].colSums[primaryNumCol]!;
        if (sumDiff !== 0) return sumDiff;
        return b[1].count - a[1].count;
      });

      const groups: NativeCategoryGroup[] = sortedEntries.map(([key, entry]) => {
        const sumsRecord: Record<string, number> = {};
        const sumsByCol: NativeCategoryNumericSum[] = [];
        for (const nc of numericColIndices) {
          const ncLetter = columnLabel(nc);
          const ncHeader = trimmedHeaders[nc] ?? '';
          const colKey = ncHeader !== '' ? ncHeader : ncLetter;
          const val = entry.colSums[nc]!;
          sumsRecord[colKey] = val;
          sumsByCol.push({
            colIndex: nc,
            colLetter: ncLetter,
            header: ncHeader,
            sum: val,
          });
        }
        return {
          key,
          count: entry.count,
          sums: sumsRecord,
          sumsByCol,
        };
      });

      categories.push({
        colIndex: catCol,
        colLetter: columnLabel(catCol),
        header: trimmedHeaders[catCol] ?? '',
        distinctCount: catMap.size,
        groups,
      });
    }
  }

  return {
    sheetName: sheet.name,
    rowCount,
    colCount,
    totalCells,
    nonEmptyCells,
    emptyCells,
    formulaCells,
    missingFormulaResults,
    headerRowIndex,
    headers: trimmedHeaders,
    dataRowCount,
    totalRowCount,
    totalRows,
    columns,
    categories,
  };
}
