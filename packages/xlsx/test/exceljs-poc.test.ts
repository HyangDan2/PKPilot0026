import { readFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { diffWorkbooks, isFormula, workbookSummary } from '../src/index.js';
import { createDemoWorkbook } from '../src/demo.js';
import type { Cell, Sheet, Workbook } from '../src/index.js';
import { EXCELJS_CAPABILITIES, readXlsx, writeXlsx } from '../src/exceljs/index.js';

const here = dirname(fileURLToPath(import.meta.url));
const fixture = (name: string): string => resolve(here, '../../../fixtures/xlsx', name);

function sheetOf(workbook: Workbook, name: string): Sheet {
  const sheet = workbook.sheets.find((candidate) => candidate.name === name);
  if (sheet === undefined) throw new Error(`시트 없음: ${name}`);
  return sheet;
}

function cellAt(sheet: Sheet, row: number, column: number): Cell {
  const cell = sheet.rows[row]?.[column];
  if (cell === undefined) throw new Error(`${sheet.name} R${row + 1}C${column + 1} 셀 없음`);
  return cell;
}

describe('B004 — ExcelJS 실행 PoC (실제 XLSX 생성·읽기)', () => {
  it('모델 → .xlsx → 모델 왕복이 무손실이다', async () => {
    const model = createDemoWorkbook();
    const bytes = await writeXlsx(model);

    expect(bytes.byteLength).toBeGreaterThan(4_000);
    // ZIP 시그니처(PK\x03\x04) — 실제 OPC 컨테이너가 만들어졌다.
    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);
    expect(bytes[2]).toBe(0x03);
    expect(bytes[3]).toBe(0x04);

    const parsed = await readXlsx(bytes);
    expect(parsed.sheets.map((sheet) => sheet.name)).toEqual(['표지', '매출 요약', '일정', '체크리스트']);
    expect(diffWorkbooks(model, parsed, { compareFormulaResults: true })).toEqual([]);
    expect(workbookSummary(parsed)).toEqual(workbookSummary(model));
  });

  it('B005 — 수식·서식·병합·틀 고정·열 너비가 보존된다', async () => {
    const parsed = await readXlsx(await writeXlsx(createDemoWorkbook()));

    const sales = sheetOf(parsed, '매출 요약');
    const total = cellAt(sales, 6, 5); // 합계 행(7행)의 F열
    expect(isFormula(total.value)).toBe(true);
    if (isFormula(total.value)) {
      expect(total.value.formula).toContain('SUM(F2:F6)');
      expect(total.value.result).toBe(146_430_000);
    }
    expect(total.style).toMatchObject({ bold: true, fill: '#F4F1FC', numFmt: '#,##0' });

    const header = cellAt(sales, 0, 0);
    expect(header.style).toMatchObject({ bold: true, color: '#FFFFFF', fill: '#8B6CE8', align: 'center' });

    const growth = cellAt(sales, 1, 6);
    expect(isFormula(growth.value)).toBe(true);
    if (isFormula(growth.value)) expect(growth.value.formula).toBe('(E2-B2)/B2');
    expect(growth.style?.numFmt).toBe('0.0%');

    expect(sales.merges).toEqual([]);
    expect(sales.frozen).toEqual({ rows: 1, columns: 1 });
    expect(sales.columns?.[0]?.width).toBe(10);
    expect(sales.tabColor).toBe('#8B6CE8');

    const cover = sheetOf(parsed, '표지');
    expect(cover.merges).toEqual(['A1:D1']);
    // 병합 슬레이브 셀은 비어 있어야 한다(앵커만 값 보유).
    expect(cellAt(cover, 0, 1).value).toBeNull();
  });

  it('커밋된 fixture가 현재 코드로 다시 읽힌다', async () => {
    const bytes = new Uint8Array(await readFile(fixture('demo-workbook.xlsx')));
    const parsed = await readXlsx(bytes);
    expect(parsed.sheets).toHaveLength(4);
    expect(diffWorkbooks(createDemoWorkbook(), parsed)).toEqual([]);
  });

  it('2,000행 규모에서도 왕복이 성립하고 시간 예산 안에 든다', async () => {
    const rows: Cell[][] = [['번호', '항목', '수량', '단가', '금액', '비고'].map((value) => ({ value }))];
    for (let i = 1; i <= 2_000; i += 1) {
      rows.push([
        { value: i },
        { value: `항목 ${i}` },
        { value: (i % 17) + 1 },
        { value: 1_000 + (i % 500) },
        { value: { formula: `C${i + 1}*D${i + 1}`, result: ((i % 17) + 1) * (1_000 + (i % 500)) } },
        { value: i % 2 === 0 ? '짝' : '홀' },
      ]);
    }
    const model: Workbook = { meta: { title: 'scale' }, sheets: [{ name: 'scale', rows }] };

    const startedAt = performance.now();
    const bytes = await writeXlsx(model);
    const parsed = await readXlsx(bytes);
    const elapsed = performance.now() - startedAt;

    expect(parsed.sheets[0]?.rows).toHaveLength(2_001);
    expect(diffWorkbooks(model, parsed)).toEqual([]);
    expect(elapsed).toBeLessThan(20_000);
    // 기록용 — CI 로그에서 실제 소요 시간을 확인할 수 있게 남긴다.
    console.info(`[B004] 2,001행 왕복: ${Math.round(elapsed)} ms, ${bytes.byteLength.toLocaleString()} bytes`);
  });

  it('드라이버 역량 선언이 문서와 일치한다', () => {
    expect(EXCELJS_CAPABILITIES.license).toBe('MIT');
    expect(EXCELJS_CAPABILITIES.formulas).toBe(true);
    expect(EXCELJS_CAPABILITIES.browserRuntime).toBe('bundle');
  });
});
