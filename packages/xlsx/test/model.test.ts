import { describe, expect, it } from 'vitest';

import {
  cellAddress,
  cellText,
  columnIndex,
  columnLabel,
  diffWorkbooks,
  isFormula,
  parseCellAddress,
  sheetToCsv,
  sheetFromTable,
  workbookSummary,
} from '../src/index.js';
import type { Workbook } from '../src/index.js';

describe('A1 주소 계산', () => {
  it('열 인덱스와 열 문자를 왕복 변환한다', () => {
    expect(columnLabel(0)).toBe('A');
    expect(columnLabel(25)).toBe('Z');
    expect(columnLabel(26)).toBe('AA');
    expect(columnLabel(701)).toBe('ZZ');
    expect(columnLabel(702)).toBe('AAA');
    for (const index of [0, 1, 25, 26, 51, 52, 701, 702, 16_383]) {
      expect(columnIndex(columnLabel(index))).toBe(index);
    }
  });

  it('셀 주소를 만들고 되돌린다', () => {
    expect(cellAddress(0, 0)).toBe('A1');
    expect(cellAddress(4, 2)).toBe('C5');
    expect(parseCellAddress('C5')).toEqual({ row: 4, column: 2 });
    expect(parseCellAddress('aa10')).toEqual({ row: 9, column: 26 });
  });

  it('잘못된 주소는 거부한다', () => {
    expect(() => columnLabel(-1)).toThrow(RangeError);
    expect(() => columnIndex('A1')).toThrow(RangeError);
    expect(() => parseCellAddress('1A')).toThrow(RangeError);
  });
});

describe('셀 값 처리', () => {
  it('수식 셀을 판별하고 캐시 결과를 텍스트로 돌려준다', () => {
    const formula = { formula: 'SUM(B2:E2)', result: 55_470_000 };
    expect(isFormula(formula)).toBe(true);
    expect(isFormula('합계')).toBe(false);
    expect(cellText(formula)).toBe('55470000');
    expect(cellText({ formula: 'NOW()' })).toBe('');
    expect(cellText(null)).toBe('');
    expect(cellText(0)).toBe('0');
  });
});

describe('CSV 변환', () => {
  it('구분자·따옴표·개행을 RFC4180으로 이스케이프한다', () => {
    const sheet = sheetFromTable('t', [
      ['이름', '메모'],
      ['향단이', '쉼표, 있음'],
      ['인용"부', '줄\n바꿈'],
    ]);
    const csv = sheetToCsv(sheet);
    expect(csv).toBe('이름,메모\r\n향단이,"쉼표, 있음"\r\n"인용""부","줄\n바꿈"\r\n');
  });

  it('BOM 옵션과 다른 구분자를 지원한다', () => {
    const sheet = sheetFromTable('t', [['a', 'b']]);
    expect(sheetToCsv(sheet, { delimiter: '\t', bom: true }).startsWith('\uFEFF')).toBe(true);
    expect(sheetToCsv(sheet, { delimiter: ';' })).toBe('a;b\r\n');
  });

  it('헤더 행은 강조 서식을 받는다', () => {
    const [header, body] = sheetFromTable('t', [['a'], ['b']], { header: true }).rows;
    expect(header?.[0]?.style).toEqual({ bold: true, fill: '#F1ECFE' });
    expect(body?.[0]?.style).toBeUndefined();
  });
});

/** 비교 테스트용 고정 워크북 — 값/서식을 인자로 바꿔 만든다. */
function makeWorkbook(options: { value?: number; bold?: boolean } = {}): Workbook {
  const value = options.value ?? 1;
  const bold = options.bold ?? true;
  return {
    meta: { title: 't' },
    sheets: [
      {
        name: 'S1',
        rows: [[{ value: 'A' }, { value, style: { bold } }], [{ value: { formula: 'A1', result: 1 } }]],
      },
    ],
  };
}

describe('워크북 비교·요약', () => {
  it('동일 모델은 차이가 없다', () => {
    expect(diffWorkbooks(makeWorkbook(), makeWorkbook())).toEqual([]);
  });

  it('값 차이를 잡아낸다', () => {
    const diffs = diffWorkbooks(makeWorkbook(), makeWorkbook({ value: 2 }));
    expect(diffs).toHaveLength(1);
    expect(diffs[0]?.path).toBe('S1!R1C2');
  });

  it('서식 차이는 옵션으로 무시할 수 있다', () => {
    const other = makeWorkbook({ bold: false });
    expect(diffWorkbooks(makeWorkbook(), other)).toHaveLength(1);
    expect(diffWorkbooks(makeWorkbook(), other, { compareStyles: false })).toHaveLength(0);
  });

  it('시트 수 차이를 잡아낸다', () => {
    const diffs = diffWorkbooks(makeWorkbook(), { meta: {}, sheets: [] });
    expect(diffs[0]?.path).toBe('#sheets');
  });

  it('요약 통계를 센다', () => {
    expect(workbookSummary(makeWorkbook())).toEqual({ sheets: 1, rows: 2, cells: 3, formulas: 1, merges: 0 });
  });
});
