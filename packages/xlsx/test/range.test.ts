import { describe, expect, it } from 'vitest';

import { cellAddress } from '../src/address.js';
import type { Cell, Workbook } from '../src/model.js';
import {
  RangeInputError,
  clearRange,
  mergeCellStyle,
  mergeContaining,
  mergeRange,
  mergesIntersecting,
  parseMatrixText,
  parseRange,
  rangeAddress,
  rangeFromPositions,
  rangesOverlap,
  readRange,
  setRangeStyle,
  unmergeRange,
  writeRange,
} from '../src/browser/range.js';
import { setCellInput } from '../src/browser/edit.js';

function table(rows: ReadonlyArray<ReadonlyArray<Cell['value']>>): Workbook {
  return {
    meta: { title: '범위 테스트' },
    sheets: [
      {
        name: 'Data',
        rows: rows.map((row) => row.map((value): Cell => ({ value }))),
      },
      { name: 'Other', rows: [[{ value: null }]] },
    ],
  };
}

function grid(sheet: { rows: readonly (readonly Cell[])[] }): string[][] {
  return sheet.rows.map((row) => row.map((cell) => (cell.value === null ? '' : String(cell.value))));
}

describe('범위 표기', () => {
  it('A1 · A1:B2 · 시트!범위를 해석하고 정규화한다', () => {
    expect(rangeAddress(parseRange('B2:D5'))).toBe('B2:D5');
    expect(rangeAddress(parseRange('D5:B2'))).toBe('B2:D5');
    expect(rangeAddress(parseRange('a1'))).toBe('A1');
    const withSheet = parseRange("'매출 요약'!B2:C3");
    expect(withSheet.sheet).toBe('매출 요약');
    expect(rangeAddress(withSheet)).toBe('B2:C3');
  });

  it('잘못된 표기는 RangeInputError', () => {
    expect(() => parseRange('')).toThrow(RangeInputError);
    expect(() => parseRange('A1:B2:C3')).toThrow(RangeInputError);
    expect(() => parseRange('1A')).toThrow(RangeInputError);
    expect(() => parseRange('A0')).toThrow(RangeInputError);
  });

  it('겹침 판정은 경계를 포함한다', () => {
    expect(rangesOverlap(parseRange('A1:B2'), parseRange('B2:C3'))).toBe(true);
    expect(rangesOverlap(parseRange('A1:B2'), parseRange('C3:D4'))).toBe(false);
    expect(rangeAddress(rangeFromPositions({ row: 3, column: 2 }, { row: 1, column: 0 }))).toBe('A2:C4');
  });
});

describe('범위 읽기', () => {
  it('데이터 밖은 빈 셀로 채우고 통계를 낸다', () => {
    const workbook = table([
      ['이름', '수량'],
      ['사과', 3],
    ]);
    const read = readRange(workbook, 'Data', 'A1:C3');
    expect(read.address).toBe('A1:C3');
    expect(read.rows).toHaveLength(3);
    expect(read.rows[0]?.[0]?.text).toBe('이름');
    expect(read.rows[2]?.[2]?.value).toBeNull();
    expect(read.stats).toEqual({ cells: 9, filled: 4, formulas: 0, styled: 0 });
  });

  it('다른 시트를 지정하면 거부한다', () => {
    const workbook = table([['a']]);
    expect(() => readRange(workbook, 'Data', 'Other!A1')).toThrow(RangeInputError);
    expect(() => readRange(workbook, '없음', 'A1')).toThrow(/시트가 없습니다/);
  });
});

describe('범위 쓰기', () => {
  it('행렬을 순서대로 쓰고, 단일 셀에 행렬을 주면 범위를 넓힌다', () => {
    const workbook = table([['a']]);
    const result = writeRange(workbook, 'Data', 'B2', [
      ['1', '2'],
      ['=A1&"x"', 'TRUE'],
    ]);
    expect(result.address).toBe('B2:C3');
    expect(result.written).toBe(4);
    const sheet = result.workbook.sheets[0];
    expect(sheet?.rows[1]?.[1]?.value).toBe(1);
    expect(sheet?.rows[2]?.[2]?.value).toBe(true);
    expect(sheet?.rows[2]?.[1]?.value).toEqual({ formula: 'A1&"x"' });
    // 원본 불변
    expect(workbook.sheets[0]?.rows).toHaveLength(1);
  });

  it('범위보다 큰 행렬은 거부한다', () => {
    const workbook = table([['a']]);
    expect(() => writeRange(workbook, 'Data', 'A1:B2', [['1', '2', '3']])).toThrow(/범위/);
  });

  it('병합 슬레이브 셀은 건너뛴다', () => {
    const merged = mergeRange(table([['제목', 'x'], ['y', 'z']]), 'Data', 'A1:B1');
    const result = writeRange(merged.workbook, 'Data', 'A1:B1', [['새 제목', '무시']]);
    expect(result.written).toBe(1);
    expect(result.skipped).toBe(1);
    const sheet = result.workbook.sheets[0];
    expect(sheet?.rows[0]?.[0]?.value).toBe('새 제목');
    expect(sheet?.rows[0]?.[1]?.value).toBeNull();
  });

  it('탭·줄바꿈 행렬 파서', () => {
    expect(parseMatrixText('1\t2\n3\t4')).toEqual([
      ['1', '2'],
      ['3', '4'],
    ]);
    expect(parseMatrixText('1,2,3')).toEqual([['1', '2', '3']]);
    expect(parseMatrixText('a\tb,c')).toEqual([['a', 'b,c']]);
  });
});

describe('범위 지우기', () => {
  it('기본은 서식까지 지우고, keepStyle이면 값만 지운다', () => {
    const styled = setRangeStyle(table([['a', 'b']]), 'Data', 'A1:B1', { bold: true });
    const cleared = clearRange(styled.workbook, 'Data', 'A1:B1');
    expect(cleared.cleared).toBe(2);
    expect(cleared.workbook.sheets[0]?.rows[0]?.[0]?.style).toBeUndefined();

    const kept = clearRange(styled.workbook, 'Data', 'A1:B1', { keepStyle: true });
    expect(kept.workbook.sheets[0]?.rows[0]?.[0]?.style).toEqual({ bold: true });
    expect(kept.workbook.sheets[0]?.rows[0]?.[0]?.value).toBeNull();
  });
});

describe('범위 서식', () => {
  it('기존 서식에 병합하고 null로 해제한다', () => {
    const workbook = setRangeStyle(table([['a', 'b']]), 'Data', 'A1', { bold: true });
    const result = setRangeStyle(workbook.workbook, 'Data', 'A1:B1', {
      fill: '#8b6ce8',
      numFmt: '#,##0',
      align: 'center',
    });
    const first = result.workbook.sheets[0]?.rows[0]?.[0];
    expect(first?.style).toEqual({ bold: true, fill: '#8B6CE8', numFmt: '#,##0', align: 'center' });
    const second = result.workbook.sheets[0]?.rows[0]?.[1];
    expect(second?.style).toEqual({ fill: '#8B6CE8', numFmt: '#,##0', align: 'center' });

    const removed = setRangeStyle(result.workbook, 'Data', 'A1', { bold: null, align: 'general' });
    expect(removed.workbook.sheets[0]?.rows[0]?.[0]?.style).toEqual({ fill: '#8B6CE8', numFmt: '#,##0' });
  });

  it('mergeCellStyle은 색을 정규화하고 잘못된 색은 거부한다', () => {
    expect(mergeCellStyle({ bold: true }, { color: '#ff0000' })).toEqual({ bold: true, color: '#FF0000' });
    expect(() => mergeCellStyle(undefined, { fill: 'red' })).toThrow(RangeInputError);
    expect(mergeCellStyle(undefined, {})).toBeUndefined();
  });
});

describe('병합', () => {
  it('병합하면 앵커 값만 남고 슬레이브 값은 비워진다', () => {
    const workbook = table([
      ['제목', '버림'],
      [1, 2],
    ]);
    const result = mergeRange(workbook, 'Data', 'A1:B1');
    expect(result.address).toBe('A1:B1');
    expect(result.workbook.sheets[0]?.merges).toEqual(['A1:B1']);
    expect(result.workbook.sheets[0]?.rows[0]?.[0]?.value).toBe('제목');
    expect(result.workbook.sheets[0]?.rows[0]?.[1]?.value).toBeNull();
    expect(result.workbook.sheets[0]?.rows[1]?.[1]?.value).toBe(2);
  });

  it('한 셀·중복·겹침은 거부한다', () => {
    const workbook = table([['a', 'b'], ['c', 'd']]);
    expect(() => mergeRange(workbook, 'Data', 'A1')).toThrow(/한 셀/);
    const merged = mergeRange(workbook, 'Data', 'A1:B1');
    expect(() => mergeRange(merged.workbook, 'Data', 'A1:B1')).toThrow(/이미 병합/);
    expect(() => mergeRange(merged.workbook, 'Data', 'B1:C2')).toThrow(/겹칩니다/);
  });

  it('선택과 겹치는 병합만 해제한다', () => {
    let workbook = mergeRange(table([['a']]), 'Data', 'A1:B1').workbook;
    workbook = mergeRange(workbook, 'Data', 'C1:D1').workbook;
    const sheet = workbook.sheets[0];
    if (sheet === undefined) throw new Error('sheet');
    expect(mergesIntersecting(sheet, parseRange('B1'))).toHaveLength(1);
    expect(mergeContaining(sheet, { row: 0, column: 2 })?.reference).toBe('C1:D1');
    const unmerged = unmergeRange(workbook, 'Data', 'C1');
    expect(unmerged.merges).toEqual(['A1:B1']);
    expect(() => unmergeRange(unmerged.workbook, 'Data', 'C1')).toThrow(/병합이 없습니다/);
  });
});

describe('셀 편집과의 관계', () => {
  it('문자열 입력이 수식·숫자·불리언으로 해석된다', () => {
    let workbook = table([['a']]);
    workbook = setCellInput(workbook, 'Data', 'B2', '=SUM(A1:A3)').workbook;
    expect(workbook.sheets[0]?.rows[1]?.[1]?.value).toEqual({ formula: 'SUM(A1:A3)' });
    expect(cellAddress(1, 1)).toBe('B2');
    expect(grid(workbook.sheets[0] ?? { rows: [] })[1]?.[0]).toBe('');
  });
});
