import { describe, expect, it } from 'vitest';

import {
  SUPPORTED_FUNCTIONS,
  createSheetContext,
  evaluateCell,
  evaluateFormula,
  recalculateWorkbook,
  summarizeSheetNative,
  writeXlsxBrowser,
} from '../src/index.js';
import type { Cell, Sheet, Workbook } from '../src/index.js';
import { XlsxDocument } from '../src/session.js';

function makeSalesSheet(): Sheet {
  return {
    name: 'Sales',
    rows: [
      [{ value: 'Region' }, { value: 'Category' }, { value: 'Quarter' }, { value: 'Amount' }, { value: 'Units' }],
      [{ value: 'North' }, { value: 'Hardware' }, { value: 'Q1' }, { value: 1000 }, { value: 10 }],
      [{ value: 'North' }, { value: 'Software' }, { value: 'Q1' }, { value: 2500 }, { value: 5 }],
      [{ value: 'South' }, { value: 'Hardware' }, { value: 'Q1' }, { value: 1500 }, { value: 15 }],
      [{ value: 'North' }, { value: 'Hardware' }, { value: 'Q2' }, { value: 3000 }, { value: 20 }],
      [{ value: 'South' }, { value: 'Software' }, { value: 'Q2' }, { value: 4000 }, { value: 8 }],
      [{ value: 'East' }, { value: 'Hardware' }, { value: 'Q2' }, { value: 500 }, { value: 4 }],
    ],
  };
}

describe('P2 #10 — Enterprise Formula Engine Expansion (50+ functions)', () => {
  it('exposes at least 50 supported functions in SUPPORTED_FUNCTIONS', () => {
    expect(SUPPORTED_FUNCTIONS.length).toBeGreaterThanOrEqual(50);
    const set = new Set<string>(SUPPORTED_FUNCTIONS);
    for (const fn of [
      'SUMIFS',
      'COUNTIFS',
      'AVERAGEIFS',
      'XLOOKUP',
      'HLOOKUP',
      'CHOOSE',
      'IFNA',
      'AND',
      'OR',
      'NOT',
      'ISBLANK',
      'ISNUMBER',
      'ISTEXT',
      'ISERROR',
      'DATE',
      'YEAR',
      'MONTH',
      'DAY',
      'TODAY',
      'EOMONTH',
      'EDATE',
      'DATEDIF',
      'MEDIAN',
      'STDEV',
      'STDEV.S',
      'STDEVP',
      'STDEV.P',
      'VAR',
      'VAR.S',
      'RANK',
      'INT',
      'MOD',
      'POWER',
      'SQRT',
      'SIGN',
      'LARGE',
      'SMALL',
      'TEXT',
      'SUBSTITUTE',
      'FIND',
      'SEARCH',
      'VALUE',
    ]) {
      expect(set.has(fn)).toBe(true);
    }
  });

  it('evaluates multi-criteria aggregation (SUMIFS, COUNTIFS, AVERAGEIFS)', () => {
    const ctx = createSheetContext(makeSalesSheet());
    expect(evaluateFormula('SUMIFS(D2:D7, A2:A7, "North", B2:B7, "Hardware")', ctx)).toEqual({
      ok: true,
      value: 4000,
    });
    expect(evaluateFormula('COUNTIFS(A2:A7, "North", D2:D7, ">=2000")', ctx)).toEqual({
      ok: true,
      value: 2,
    });
    expect(evaluateFormula('AVERAGEIFS(D2:D7, B2:B7, "Hardware", C2:C7, "Q1")', ctx)).toEqual({
      ok: true,
      value: 1250,
    });
    expect(evaluateFormula('AVERAGEIFS(D2:D7, A2:A7, "West")', ctx).error).toBe('div0');
  });

  it('evaluates lookup & reference functions (XLOOKUP, HLOOKUP, CHOOSE)', () => {
    const sheet: Sheet = {
      name: 'Lookup',
      rows: [
        [{ value: 'SKU' }, { value: 'Name' }, { value: 'Price' }],
        [{ value: 'A10' }, { value: 'Alpha' }, { value: 100 }],
        [{ value: 'B20' }, { value: 'Beta' }, { value: 250 }],
        [{ value: 'C30' }, { value: 'Gamma' }, { value: 400 }],
        [{ value: 'B20' }, { value: 'Beta-Rev2' }, { value: 275 }],
      ],
    };
    const ctx = createSheetContext(sheet);

    // Exact match + reverse lookup + if_not_found fallback
    expect(evaluateFormula('XLOOKUP("B20", A2:A5, B2:B5)', ctx).value).toBe('Beta');
    expect(evaluateFormula('XLOOKUP("B20", A2:A5, B2:B5, "missing", 0, -1)', ctx).value).toBe('Beta-Rev2');
    expect(evaluateFormula('XLOOKUP("Z99", A2:A5, B2:B5, "Not Found")', ctx).value).toBe('Not Found');
    expect(evaluateFormula('XLOOKUP("Z99", A2:A5, B2:B5)', ctx).error).toBe('na');

    // Approximate match_mode (-1 next smaller, 1 next larger) with omitted if_not_found
    expect(evaluateFormula('XLOOKUP(300, C2:C4, B2:B4, , -1)', ctx).value).toBe('Beta');
    expect(evaluateFormula('XLOOKUP(300, C2:C4, B2:B4, , 1)', ctx).value).toBe('Gamma');
    // Wildcard match_mode = 2
    expect(evaluateFormula('XLOOKUP("Gam*", B2:B5, C2:C5, "none", 2)', ctx).value).toBe(400);

    // HLOOKUP
    const hSheet: Sheet = {
      name: 'Horiz',
      rows: [
        [{ value: 'Q1' }, { value: 'Q2' }, { value: 'Q3' }, { value: 'Q4' }],
        [{ value: 10 }, { value: 20 }, { value: 30 }, { value: 40 }],
        [{ value: 100 }, { value: 200 }, { value: 300 }, { value: 400 }],
      ],
    };
    const hCtx = createSheetContext(hSheet);
    expect(evaluateFormula('HLOOKUP("Q3", A1:D3, 3, FALSE)', hCtx).value).toBe(300);
    expect(evaluateFormula('XLOOKUP("Q2", A1:D1, A3:D3)', hCtx).value).toBe(200);

    // CHOOSE (lazy evaluation avoids 1/0 on unselected branch)
    expect(evaluateFormula('CHOOSE(2, 1/0, "picked", "other")', ctx).value).toBe('picked');
    expect(evaluateFormula('CHOOSE(5, "a", "b")', ctx).error).toBe('value');
  });

  it('evaluates logical & error inspection functions (IFNA, AND, OR, NOT, IS*)', () => {
    const sheet: Sheet = {
      name: 'Logic',
      rows: [[{ value: null }, { value: 42 }, { value: 'hello' }, { value: true }, { value: false }]],
    };
    const ctx = createSheetContext(sheet);

    expect(evaluateFormula('AND(TRUE, 1, 2>1)', ctx).value).toBe(true);
    expect(evaluateFormula('AND(TRUE, FALSE)', ctx).value).toBe(false);
    expect(evaluateFormula('OR(FALSE, 0, 5>3)', ctx).value).toBe(true);
    expect(evaluateFormula('OR(FALSE, 0)', ctx).value).toBe(false);
    expect(evaluateFormula('NOT(FALSE)', ctx).value).toBe(true);
    expect(evaluateFormula('ISBLANK(A1)', ctx).value).toBe(true);
    expect(evaluateFormula('ISBLANK(C1)', ctx).value).toBe(false);
    expect(evaluateFormula('ISNUMBER(B1)', ctx).value).toBe(true);
    expect(evaluateFormula('ISNUMBER(C1)', ctx).value).toBe(false);
    expect(evaluateFormula('ISTEXT(C1)', ctx).value).toBe(true);
    expect(evaluateFormula('ISERROR(1/0)', ctx).value).toBe(true);
    expect(evaluateFormula('ISERROR(B1)', ctx).value).toBe(false);

    // IFNA catches #N/A but does NOT swallow #DIV/0!
    expect(evaluateFormula('IFNA(VLOOKUP("nope", B1:C1, 2, FALSE), "fallback")', ctx).value).toBe('fallback');
    expect(evaluateFormula('IFNA(1/0, "fallback")', ctx).error).toBe('div0');
  });

  it('evaluates Excel 1900 serial date functions (DATE, YEAR, MONTH, DAY, TODAY, EOMONTH, EDATE, DATEDIF)', () => {
    const ctx = createSheetContext({ name: 'Dates', rows: [] });

    // 2024-01-15 -> Excel serial 45306
    expect(evaluateFormula('DATE(2024, 1, 15)', ctx).value).toBe(45306);
    expect(evaluateFormula('YEAR(45306)', ctx).value).toBe(2024);
    expect(evaluateFormula('MONTH(45306)', ctx).value).toBe(1);
    expect(evaluateFormula('DAY(45306)', ctx).value).toBe(15);

    // TODAY returns a valid integer Excel serial >= 45000
    const today = evaluateFormula('TODAY()', ctx);
    expect(today.ok).toBe(true);
    expect(typeof today.value).toBe('number');
    expect(Number.isInteger(today.value)).toBe(true);
    expect(today.value as number).toBeGreaterThan(45000);

    // EOMONTH & EDATE across leap-year February 2024
    expect(evaluateFormula('DAY(EOMONTH(DATE(2024, 1, 15), 1))', ctx).value).toBe(29);
    expect(evaluateFormula('MONTH(EDATE(DATE(2024, 1, 31), 1))', ctx).value).toBe(2);
    expect(evaluateFormula('DAY(EDATE(DATE(2024, 1, 31), 1))', ctx).value).toBe(29);

    // DATEDIF
    expect(evaluateFormula('DATEDIF(DATE(2023, 3, 15), DATE(2025, 6, 20), "Y")', ctx).value).toBe(2);
    expect(evaluateFormula('DATEDIF(DATE(2023, 3, 15), DATE(2025, 6, 20), "M")', ctx).value).toBe(27);
    expect(evaluateFormula('DATEDIF(DATE(2023, 3, 15), DATE(2025, 6, 20), "YM")', ctx).value).toBe(3);
    expect(evaluateFormula('DATEDIF(DATE(2023, 3, 15), DATE(2025, 6, 20), "MD")', ctx).value).toBe(5);
    expect(evaluateFormula('DATEDIF(DATE(2024, 1, 1), DATE(2024, 1, 31), "D")', ctx).value).toBe(30);
  });

  it('evaluates statistical & math functions (MEDIAN, STDEV*, VAR*, RANK, INT, MOD, POWER, SQRT, SIGN, LARGE, SMALL)', () => {
    const sheet: Sheet = {
      name: 'Stats',
      rows: [
        [{ value: 10 }, { value: 20 }, { value: 30 }, { value: 40 }, { value: 50 }],
        [{ value: 10 }, { value: 20 }, { value: 30 }, { value: 40 }],
      ],
    };
    const ctx = createSheetContext(sheet);

    expect(evaluateFormula('MEDIAN(A1:E1)', ctx).value).toBe(30);
    expect(evaluateFormula('MEDIAN(A2:D2)', ctx).value).toBe(25);
    expect(evaluateFormula('VAR(A1:E1)', ctx).value).toBeCloseTo(250, 8);
    expect(evaluateFormula('VAR.S(A1:E1)', ctx).value).toBeCloseTo(250, 8);
    expect(evaluateFormula('STDEV(A1:E1)', ctx).value).toBeCloseTo(Math.sqrt(250), 8);
    expect(evaluateFormula('STDEV.S(A1:E1)', ctx).value).toBeCloseTo(Math.sqrt(250), 8);
    expect(evaluateFormula('STDEVP(A1:E1)', ctx).value).toBeCloseTo(Math.sqrt(200), 8);
    expect(evaluateFormula('STDEV.P(A1:E1)', ctx).value).toBeCloseTo(Math.sqrt(200), 8);

    expect(evaluateFormula('RANK(40, A1:E1)', ctx).value).toBe(2);
    expect(evaluateFormula('RANK(40, A1:E1, 1)', ctx).value).toBe(4);
    expect(evaluateFormula('LARGE(A1:E1, 2)', ctx).value).toBe(40);
    expect(evaluateFormula('SMALL(A1:E1, 2)', ctx).value).toBe(20);

    expect(evaluateFormula('INT(-3.2)', ctx).value).toBe(-4);
    expect(evaluateFormula('MOD(10, 3)', ctx).value).toBe(1);
    expect(evaluateFormula('MOD(-10, 3)', ctx).value).toBe(2);
    expect(evaluateFormula('POWER(2, 10)', ctx).value).toBe(1024);
    expect(evaluateFormula('SQRT(81)', ctx).value).toBe(9);
    expect(evaluateFormula('SQRT(-1)', ctx).error).toBe('value');
    expect(evaluateFormula('SIGN(-42)', ctx).value).toBe(-1);
    expect(evaluateFormula('SIGN(0)', ctx).value).toBe(0);
    expect(evaluateFormula('SIGN(7)', ctx).value).toBe(1);
  });

  it('evaluates text & formatting functions (TEXT, SUBSTITUTE, FIND, SEARCH, VALUE)', () => {
    const ctx = createSheetContext({ name: 'Text', rows: [] });

    expect(evaluateFormula('TEXT(1234567.89, "#,##0")', ctx).value).toBe('1,234,568');
    expect(evaluateFormula('TEXT(12.3, "0.00")', ctx).value).toBe('12.30');
    expect(evaluateFormula('TEXT(0.256, "0%")', ctx).value).toBe('26%');
    expect(evaluateFormula('TEXT(0.256, "0.0%")', ctx).value).toBe('25.6%');
    expect(evaluateFormula('TEXT(DATE(2024, 3, 5), "yyyy-mm-dd")', ctx).value).toBe('2024-03-05');

    expect(evaluateFormula('SUBSTITUTE("a-b-a-b", "a", "X")', ctx).value).toBe('X-b-X-b');
    expect(evaluateFormula('SUBSTITUTE("a-b-a-b", "a", "X", 2)', ctx).value).toBe('a-b-X-b');

    expect(evaluateFormula('FIND("Pro", "Enterprise Pro Suite")', ctx).value).toBe(12);
    expect(evaluateFormula('FIND("pro", "Enterprise Pro Suite")', ctx).error).toBe('value');
    expect(evaluateFormula('SEARCH("pro", "Enterprise Pro Suite")', ctx).value).toBe(12);
    expect(evaluateFormula('SEARCH("p?o", "Enterprise Pro Suite")', ctx).value).toBe(12);

    expect(evaluateFormula('VALUE("$1,234.50")', ctx).value).toBe(1234.5);
    expect(evaluateFormula('VALUE("25%")', ctx).value).toBe(0.25);
    expect(evaluateFormula('VALUE("not-a-num")', ctx).error).toBe('value');
  });

  it('preserves unsupported formulas (e.g. XIRR) and keeps cached results intact', () => {
    const workbook: Workbook = {
      meta: { title: 'Preserve' },
      sheets: [
        {
          name: 'Finance',
          rows: [
            [{ value: -1000 }, { value: 45000 }],
            [{ value: 1200 }, { value: 45365 }],
            [{ value: { formula: 'XIRR(A1:A2, B1:B2)', result: 0.2 } }],
          ],
        },
      ],
    };
    const sheet = workbook.sheets[0]!;
    const evalRes = evaluateCell(sheet, 2, 0);
    expect(evalRes.ok).toBe(false);
    expect(evalRes.error).toBe('unsupported');
    expect(evalRes.value).toBe(0.2);

    const recalculated = recalculateWorkbook(workbook);
    expect(recalculated.sheets[0]?.rows[2]?.[0]?.value).toEqual({
      formula: 'XIRR(A1:A2, B1:B2)',
      result: 0.2,
    });
  });
});

describe('P2 #9 — Native Single-Pass Streaming Summary & XlsxDocument.summarizeSheet', () => {
  it('detects headers, Unicode-safe total/subtotal rows, numeric stats excluding totals, and category breakdowns', () => {
    const sheet: Sheet = {
      name: '부서실적',
      rows: [
        [{ value: '부서' }, { value: '항목' }, { value: '매출' }, { value: '비용' }],
        [{ value: '영업' }, { value: '계획 수립' }, { value: 100 }, { value: 40 }], // "계획" must NOT be flagged as total!
        [{ value: '영업' }, { value: '계정 관리' }, { value: 200 }, { value: 60 }], // "계정" must NOT be flagged as total!
        [{ value: '영업 소계' }, { value: '' }, { value: { formula: 'SUM(C2:C3)', result: 300 } }, { value: { formula: 'SUM(D2:D3)', result: 100 } }],
        [{ value: '개발' }, { value: '제품' }, { value: 500 }, { value: 200 }],
        [{ value: '개발' }, { value: '유지보수' }, { value: 300 }, { value: null }],
        [{ value: 'Subtotal' }, { value: '' }, { value: 800 }, { value: 200 }],
        [{ value: '합계' }, { value: '' }, { value: { formula: 'SUM(C2:C6)' } }, { value: { formula: 'SUM(D2:D6)', result: 300 } }],
      ],
    };

    const summary = summarizeSheetNative(sheet);
    expect(summary.sheetName).toBe('부서실적');
    expect(summary.rowCount).toBe(8);
    expect(summary.colCount).toBe(4);
    expect(summary.totalCells).toBe(32);
    expect(summary.headerRowIndex).toBe(0);
    expect(summary.headers).toEqual(['부서', '항목', '매출', '비용']);
    expect(summary.formulaCells).toBe(4);
    expect(summary.missingFormulaResults).toBe(1);

    // 3 total/subtotal rows detected: rowIndex 3 ("영업 소계" + SUM), rowIndex 6 ("Subtotal"), rowIndex 7 ("합계" + SUM)
    expect(summary.totalRowCount).toBe(3);
    expect(summary.totalRows.map((r) => r.rowIndex)).toEqual([3, 6, 7]);
    expect(summary.dataRowCount).toBe(4);

    // Numeric column "매출" (col 2) strictly excludes total rows: 100 + 200 + 500 + 300 = 1100
    const revCol = summary.columns[2]!;
    expect(revCol.kind).toBe('numeric');
    expect(revCol.count).toBe(4);
    expect(revCol.sum).toBe(1100);
    expect(revCol.avg).toBe(275);
    expect(revCol.min).toBe(100);
    expect(revCol.max).toBe(500);
    expect(revCol.empty).toBe(0);

    // Numeric column "비용" (col 3) strictly excludes total rows: 40 + 60 + 200 = 300, 1 empty
    const costCol = summary.columns[3]!;
    expect(costCol.count).toBe(3);
    expect(costCol.sum).toBe(300);
    expect(costCol.empty).toBe(1);

    // Category breakdown for "부서" excludes total rows ("영업 소계", "Subtotal", "합계")
    const deptCat = summary.categories.find((c) => c.header === '부서');
    expect(deptCat).toBeDefined();
    expect(deptCat?.distinctCount).toBe(2);
    expect(deptCat?.groups).toEqual([
      {
        key: '개발',
        count: 2,
        sums: { 매출: 800, 비용: 200 },
        sumsByCol: [
          { colIndex: 2, colLetter: 'C', header: '매출', sum: 800 },
          { colIndex: 3, colLetter: 'D', header: '비용', sum: 200 },
        ],
      },
      {
        key: '영업',
        count: 2,
        sums: { 매출: 300, 비용: 100 },
        sumsByCol: [
          { colIndex: 2, colLetter: 'C', header: '매출', sum: 300 },
          { colIndex: 3, colLetter: 'D', header: '비용', sum: 100 },
        ],
      },
    ]);
  });

  it('wires summarizeSheet onto XlsxDocument session without affecting contract behavior', () => {
    const workbook: Workbook = {
      meta: { title: 'SessionSummary' },
      sheets: [makeSalesSheet()],
    };
    const bytes = writeXlsxBrowser(workbook);
    const doc = XlsxDocument.open(bytes);

    const summary = doc.summarizeSheet('Sales');
    expect(summary).not.toBeNull();
    expect(summary?.dataRowCount).toBe(6);
    expect(summary?.columns[3]?.sum).toBe(12500);
    expect(doc.summarizeSheet('NonExistent')).toBeNull();
  });

  it('benchmarks 100,000 cells in < 250ms with exact total-row exclusion and category breakdown', () => {
    const dataRows = 9_998; // + 1 header + 1 grand total = 10,000 rows × 10 cols = 100,000 cells
    const regions = ['APAC', 'EMEA', 'AMER', 'LATAM'];
    const segments = ['Enterprise', 'MidMarket', 'SMB'];
    const rows: Cell[][] = new Array(dataRows + 2);

    rows[0] = [
      { value: 'Region' },
      { value: 'Segment' },
      { value: 'RecordId' },
      { value: 'Revenue' },
      { value: 'Cost' },
      { value: 'Tax' },
      { value: 'Units' },
      { value: 'Discount' },
      { value: 'Score' },
      { value: 'Margin' },
    ];

    let expectedRevenue = 0;
    const expectedRegionRev = new Map<string, number>();

    for (let i = 0; i < dataRows; i += 1) {
      const region = regions[i % regions.length]!;
      const segment = segments[i % segments.length]!;
      const rev = (i % 100) + 1;
      const cost = rev * 0.6;
      expectedRevenue += rev;
      expectedRegionRev.set(region, (expectedRegionRev.get(region) ?? 0) + rev);
      rows[i + 1] = [
        { value: region },
        { value: segment },
        { value: `REC-${i + 1}` }, // high-cardinality text column (dropped from categories)
        { value: rev },
        { value: cost },
        { value: rev * 0.1 },
        { value: (i % 10) + 1 },
        { value: 0.05 },
        { value: 90 + (i % 10) },
        { value: rev - cost },
      ];
    }

    // Grand total row at the bottom (must be strictly excluded from sums and categories)
    rows[dataRows + 1] = [
      { value: 'Grand Total' },
      { value: '' },
      { value: '' },
      { value: { formula: `SUM(D2:D${dataRows + 1})`, result: expectedRevenue } },
      { value: expectedRevenue * 0.6 },
      { value: expectedRevenue * 0.1 },
      { value: 50000 },
      { value: 0.05 },
      { value: 95 },
      { value: expectedRevenue * 0.4 },
    ];

    const sheet: Sheet = { name: 'Benchmark100K', rows };

    const t0 = performance.now();
    const summary = summarizeSheetNative(sheet);
    const elapsedMs = performance.now() - t0;

    expect(summary.totalCells).toBe(100_000);
    expect(summary.rowCount).toBe(10_000);
    expect(summary.colCount).toBe(10);
    expect(summary.dataRowCount).toBe(dataRows);
    expect(summary.totalRowCount).toBe(1);
    expect(summary.totalRows[0]?.rowIndex).toBe(dataRows + 1);

    // Exact sum excluding the Grand Total row
    expect(summary.columns[3]?.sum).toBe(expectedRevenue);
    expect(summary.columns[3]?.count).toBe(dataRows);

    // High-cardinality RecordId column must have distinctCount = null and NOT appear in categories
    expect(summary.columns[2]?.distinctCount).toBeNull();
    expect(summary.categories.some((c) => c.header === 'RecordId')).toBe(false);

    // Region category breakdown matches exact per-region totals
    const regionCat = summary.categories.find((c) => c.header === 'Region');
    expect(regionCat).toBeDefined();
    expect(regionCat?.distinctCount).toBe(4);
    for (const group of regionCat!.groups) {
      expect(group.sums['Revenue']).toBe(expectedRegionRev.get(group.key));
    }

    expect(elapsedMs).toBeLessThan(250);
  });
});
