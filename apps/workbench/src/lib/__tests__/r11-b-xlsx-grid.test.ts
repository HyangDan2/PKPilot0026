/**
 * R1.1 M-1 / B3 — XLSX 셀 탐색·TSV 클립보드 순수 계산·엔진 연동 테스트.
 *
 * 방향키·Tab·Enter·Home/End·Ctrl+화살표 이동 규칙과 TSV 직렬화/파싱(따옴표·탭·줄바꿈),
 * 그리고 TSV 붙여넣기 행렬이 `xlsx.range.set`으로 반영·undo되는지 실제 세션으로 확인한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import type { Cell, Sheet } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';

import {
  cellCopyText,
  isFilledCell,
  matrixToTsv,
  navActionFor,
  navigateCell,
  parseTsv,
  rangeToTsv,
  usedBounds,
} from '../xlsx-grid';
import { xlsxCellValueFromInput } from '../xlsx-session';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const BOOK = fixture('xlsx/browser-workbook.xlsx');

const cell = (value: Cell['value']): Cell => ({ value });

/** 탐색 경계 시험용 — 구멍·연속 구간·시트 경계를 모두 둔다. */
const SHEET: Sheet = {
  name: 'S',
  rows: [
    [cell('A1'), cell('B1'), cell(null), cell(null), cell('E1')],
    [cell(null), cell(null), cell(null), cell(null), cell(null)],
    [cell('A3'), cell('B3'), cell(null), cell(null), cell(null)],
    [cell('A4'), cell(null), cell(null), cell(null), cell(null)],
  ],
};
const BOUNDS = { rowCount: 4, columnCount: 5 };

describe('navActionFor — 키 → 탐색 동작', () => {
  it('방향키·Tab·Enter·Home/End와 Ctrl 조합을 구분한다', () => {
    expect(navActionFor({ key: 'ArrowDown' })).toBe('down');
    expect(navActionFor({ key: 'ArrowLeft', ctrlKey: true })).toBe('ctrlLeft');
    expect(navActionFor({ key: 'ArrowRight', metaKey: true })).toBe('ctrlRight');
    expect(navActionFor({ key: 'Tab' })).toBe('tab');
    expect(navActionFor({ key: 'Tab', shiftKey: true })).toBe('shiftTab');
    expect(navActionFor({ key: 'Enter' })).toBe('enter');
    expect(navActionFor({ key: 'Enter', shiftKey: true })).toBe('shiftEnter');
    expect(navActionFor({ key: 'Home' })).toBe('home');
    expect(navActionFor({ key: 'Home', ctrlKey: true })).toBe('ctrlHome');
    expect(navActionFor({ key: 'End' })).toBe('end');
    expect(navActionFor({ key: 'End', ctrlKey: true })).toBe('ctrlEnd');
    expect(navActionFor({ key: 'a' })).toBeNull();
    expect(navActionFor({ key: 'ArrowDown', altKey: true })).toBeNull();
  });
});

describe('navigateCell — 그리드 키보드 탐색', () => {
  it('기본 이동과 경계 고정', () => {
    expect(navigateCell(SHEET, { row: 0, column: 0 }, 'right', BOUNDS)).toEqual({ row: 0, column: 1 });
    expect(navigateCell(SHEET, { row: 0, column: 0 }, 'up', BOUNDS)).toEqual({ row: 0, column: 0 });
    expect(navigateCell(SHEET, { row: 3, column: 0 }, 'down', BOUNDS)).toEqual({ row: 3, column: 0 });
    expect(navigateCell(SHEET, { row: 0, column: 4 }, 'right', BOUNDS)).toEqual({ row: 0, column: 4 });
    expect(navigateCell(SHEET, { row: 0, column: 0 }, 'left', BOUNDS)).toEqual({ row: 0, column: 0 });
  });

  it('Tab/Shift+Tab·Enter/Shift+Enter', () => {
    expect(navigateCell(SHEET, { row: 0, column: 0 }, 'tab', BOUNDS)).toEqual({ row: 0, column: 1 });
    expect(navigateCell(SHEET, { row: 0, column: 1 }, 'shiftTab', BOUNDS)).toEqual({ row: 0, column: 0 });
    expect(navigateCell(SHEET, { row: 0, column: 4 }, 'tab', BOUNDS)).toEqual({ row: 0, column: 4 });
    expect(navigateCell(SHEET, { row: 0, column: 0 }, 'enter', BOUNDS)).toEqual({ row: 1, column: 0 });
    expect(navigateCell(SHEET, { row: 1, column: 0 }, 'shiftEnter', BOUNDS)).toEqual({ row: 0, column: 0 });
  });

  it('Home/End와 Ctrl+Home/Ctrl+End', () => {
    // End: 그 행에서 값이 있는 마지막 열. 값이 없으면 그리드 끝 열.
    expect(navigateCell(SHEET, { row: 0, column: 0 }, 'end', BOUNDS)).toEqual({ row: 0, column: 4 });
    expect(navigateCell(SHEET, { row: 2, column: 0 }, 'end', BOUNDS)).toEqual({ row: 2, column: 1 });
    expect(navigateCell(SHEET, { row: 1, column: 0 }, 'end', BOUNDS)).toEqual({ row: 1, column: 4 });
    expect(navigateCell(SHEET, { row: 2, column: 1 }, 'home', BOUNDS)).toEqual({ row: 2, column: 0 });
    expect(navigateCell(SHEET, { row: 2, column: 1 }, 'ctrlHome', BOUNDS)).toEqual({ row: 0, column: 0 });
    expect(navigateCell(SHEET, { row: 0, column: 0 }, 'ctrlEnd', BOUNDS)).toEqual({ row: 3, column: 4 });
  });

  it('Ctrl+화살표 — 인접 데이터 구간 끝 → 다음 데이터 → 시트 경계', () => {
    // A1 → B1(인접 데이터 구간의 끝)
    expect(navigateCell(SHEET, { row: 0, column: 0 }, 'ctrlRight', BOUNDS)).toEqual({ row: 0, column: 1 });
    // B1 → 건너뛰고 다음 데이터 E1
    expect(navigateCell(SHEET, { row: 0, column: 1 }, 'ctrlRight', BOUNDS)).toEqual({ row: 0, column: 4 });
    // E1 → 더 없으면 시트 오른쪽 경계
    expect(navigateCell(SHEET, { row: 0, column: 4 }, 'ctrlRight', BOUNDS)).toEqual({ row: 0, column: 4 });
    // A1 → A2는 비어 있고 다음 데이터 A3
    expect(navigateCell(SHEET, { row: 0, column: 0 }, 'ctrlDown', BOUNDS)).toEqual({ row: 2, column: 0 });
    // A3 → A4(연속 구간 끝)
    expect(navigateCell(SHEET, { row: 2, column: 0 }, 'ctrlDown', BOUNDS)).toEqual({ row: 3, column: 0 });
    // B3 → 아래에 데이터 없음 → 시트 아래 경계(3)
    expect(navigateCell(SHEET, { row: 2, column: 1 }, 'ctrlDown', BOUNDS)).toEqual({ row: 3, column: 1 });
    // A4 → 왼쪽에 데이터 없음 → 시트 왼쪽 경계(0)
    expect(navigateCell(SHEET, { row: 3, column: 0 }, 'ctrlLeft', BOUNDS)).toEqual({ row: 3, column: 0 });
    // E1 → 왼쪽 인접 D1 비어 있고 다음 데이터 B1
    expect(navigateCell(SHEET, { row: 0, column: 4 }, 'ctrlLeft', BOUNDS)).toEqual({ row: 0, column: 1 });
  });

  it('시트가 비어 있으면 Ctrl+End는 그리드 끝', () => {
    const empty: Sheet = { name: 'E', rows: [] };
    expect(usedBounds(empty)).toEqual({ lastRow: -1, lastColumn: -1 });
    expect(navigateCell(empty, { row: 0, column: 0 }, 'ctrlEnd', BOUNDS)).toEqual({ row: 3, column: 4 });
    expect(isFilledCell(empty, 0, 0)).toBe(false);
  });
});

describe('TSV 클립보드 — 직렬화·파싱', () => {
  it('탭·줄바꿈·따옴표가 든 값은 큰따옴표로 감싸고 왕복한다', () => {
    const matrix = [
      ['하나', '둘\t셋'],
      ['넷"다섯', '여섯\n일곱'],
      ['', '끝'],
    ];
    const tsv = matrixToTsv(matrix);
    expect(tsv).toBe('하나\t"둘\t셋"\n"넷""다섯"\t"여섯\n일곱"\n\t끝');
    expect(parseTsv(tsv)).toEqual(matrix);
  });

  it('빈 문자열·끝 바꿈줄·CRLF를 정리한다', () => {
    expect(parseTsv('')).toEqual([]);
    expect(parseTsv('a\tb\nc\td\n')).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ]);
    expect(parseTsv('a\tb\r\nc\td')).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ]);
    expect(parseTsv('"a\nb"\tc')).toEqual([['a\nb', 'c']]);
  });

  it('셀 복사 문자열 — 수식은 =원문, 불리언은 TRUE/FALSE, 빈 셀은 빈 문자열', () => {
    expect(cellCopyText(cell({ formula: 'B3*C3', result: 10 }))).toBe('=B3*C3');
    expect(cellCopyText(cell(3))).toBe('3');
    expect(cellCopyText(cell(true))).toBe('TRUE');
    expect(cellCopyText(cell(null))).toBe('');
    expect(cellCopyText(undefined)).toBe('');

    const sheet: Sheet = {
      name: 'T',
      rows: [
        [cell('노트북'), cell(2), cell(1850000), cell({ formula: 'B3*C3', result: 3700000 })],
        [cell(null), cell('합계'), cell(null), cell(null)],
      ],
    };
    expect(rangeToTsv(sheet, { from: { row: 0, column: 0 }, to: { row: 0, column: 3 } })).toBe(
      '노트북\t2\t1850000\t=B3*C3',
    );
    expect(rangeToTsv(sheet, { from: { row: 0, column: 0 }, to: { row: 1, column: 1 } })).toBe('노트북\t2\n\t합계');
    expect(rangeToTsv(undefined, { from: { row: 0, column: 0 }, to: { row: 0, column: 0 } })).toBe('');
  });
});

describe('XLSX 엔진 연동 — TSV 붙여넣기 행렬은 xlsx.range.set 경유', () => {
  it('파싱한 TSV 행렬을 범위에 쓰고 Undo 1단계로 되돌린다', async () => {
    const doc = XlsxDocument.open(BOOK, { documentId: 'xlsx:grid-test' });
    const beforeModel = doc.model();
    const sheetName = beforeModel.sheets[0]?.name ?? '';
    expect(sheetName).toBe('요약');

    const matrix = parseTsv('하나\t2\n=B2*10\tTRUE');
    const rows = matrix.length;
    const cols = matrix.reduce((max, row) => Math.max(max, row.length), 0);
    const range = `A8:${cols === 2 ? 'B' : 'A'}${8 + rows - 1}`;
    const values = matrix.map((row) => Array.from({ length: cols }, (_, column) => xlsxCellValueFromInput(row[column] ?? '')));

    const applied = await doc.execute<{ sheet: string; range: string }>({
      functionId: 'xlsx.range.set',
      request: { sheet: sheetName, range, values },
      history: { label: '붙여넣기', targetRef: `xlsx:${sheetName}!${range}`, breakChain: true },
    });
    expect(applied.ok).toBe(true);

    const sheet = doc.model().sheets[0];
    expect(sheet?.rows[7]?.[0]?.value).toBe('하나');
    expect(sheet?.rows[7]?.[1]?.value).toBe(2);
    expect(sheet?.rows[8]?.[0]?.value).toMatchObject({ formula: 'B2*10' });
    expect(sheet?.rows[8]?.[1]?.value).toBe(true);

    const undone = await doc.execute<{ ok: boolean }>({ functionId: 'xlsx.history.undo', request: {} });
    expect(undone.ok).toBe(true);
    const restored = doc.model().sheets[0];
    expect(restored?.rows[7]?.[0]?.value ?? null).toBeNull();
    expect(restored?.rows[8]?.[1]?.value ?? null).toBeNull();
  });
});
