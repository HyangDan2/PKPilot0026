import { describe, expect, it } from 'vitest';

import {
  WorkbookExportError,
  WorkbookOpenError,
  addSheet,
  createSheetContext,
  evaluateCell,
  evaluateFormula,
  exportFileName,
  exportWorkbook,
  getCell,
  openWorkbook,
  parseCellInput,
  recalculateWorkbook,
  removeSheet,
  renameSheet,
  runCommand,
  setCellInput,
  setCellValue,
  translateFormula,
  validateSheetName,
  workbookSummary,
  writeXlsxBrowser,
  readXlsxBrowser,
} from '../src/index.js';
import type { Workbook } from '../src/index.js';
import { COMMAND_SPECS } from '../src/browser/command.js';

function baseWorkbook(): Workbook {
  return {
    meta: { title: '엔진 테스트', generator: 'test' },
    sheets: [{ name: 'Sheet1', rows: [] }],
  };
}

function sample(): Workbook {
  return {
    meta: { title: '샘플' },
    sheets: [
      {
        name: '매출',
        rows: [
          [{ value: '품목' }, { value: '수량' }, { value: '단가' }, { value: '금액' }],
          [{ value: '노트북' }, { value: 2 }, { value: 1_000 }, { value: { formula: 'B2*C2' } }],
          [{ value: '모니터' }, { value: 3 }, { value: 500 }, { value: { formula: 'B3*C3' } }],
        ],
      },
    ],
  };
}

describe('B103 — 셀 읽기/쓰기 (원본 불변)', () => {
  it('입력 문자열을 값·수식·불리언으로 해석한다', () => {
    expect(parseCellInput('42')).toBe(42);
    expect(parseCellInput('3.14')).toBe(3.14);
    expect(parseCellInput('TRUE')).toBe(true);
    expect(parseCellInput('false')).toBe(false);
    expect(parseCellInput('')).toBeNull();
    expect(parseCellInput('글자')).toBe('글자');
    expect(parseCellInput('=SUM(A1:A2)')).toEqual({ formula: 'SUM(A1:A2)' });
    expect(parseCellInput(' == ')).toBeNull();
  });

  it('셀을 쓰면 새 워크북이 나오고 원본은 그대로다', () => {
    const original = baseWorkbook();
    const next = setCellInput(original, 'Sheet1', 'B2', '120').workbook;
    expect(getCell(next, 'Sheet1', 'B2')?.value).toBe(120);
    expect(getCell(original, 'Sheet1', 'B2')).toBeUndefined();
    expect(original.sheets[0]?.rows).toHaveLength(0);
    // 사각형 유지(빈 셀은 null로 채운다)
    expect(next.sheets[0]?.rows[1]?.map((cell) => cell.value)).toEqual([null, 120]);
  });

  it('기존 서식은 값만 바꿔도 유지된다', () => {
    const styled = setCellValue(baseWorkbook(), 'Sheet1', 'A1', '머리글', { bold: true, fill: '#F1ECFE' });
    const next = setCellInput(styled, 'Sheet1', 'A1', '바뀜').workbook;
    expect(getCell(next, 'Sheet1', 'A1')?.value).toBe('바뀜');
    expect(getCell(next, 'Sheet1', 'A1')?.style).toEqual({ bold: true, fill: '#F1ECFE' });
  });

  it('시트 추가·이름 변경·삭제 규칙을 지킨다', () => {
    const added = addSheet(baseWorkbook(), 'Sheet');
    expect(added.sheets.map((sheet) => sheet.name)).toEqual(['Sheet1', 'Sheet']);
    expect(addSheet(added, 'Sheet').sheets.map((sheet) => sheet.name)).toEqual(['Sheet1', 'Sheet', 'Sheet2']);
    expect(validateSheetName('중복', ['중복'])).toBe('duplicate');
    expect(validateSheetName('A/B', [])).toBe('invalid-char');
    expect(validateSheetName('가'.repeat(32), [])).toBe('too-long');
    const renamed = renameSheet(added, 'Sheet1', '데이터');
    expect(renamed.sheets[0]?.name).toBe('데이터');
    expect(() => renameSheet(renamed, '데이터', 'Sheet')).toThrow();
    expect(removeSheet(renamed, 'Sheet').sheets).toHaveLength(1);
    expect(() => removeSheet(baseWorkbook(), 'Sheet1')).toThrow(/마지막/);
  });
});

describe('B103 — 수식 계산(부분집합)', () => {
  const context = {
    cellValue: (row: number, column: number) => {
      const value = sample().sheets[0]?.rows[row]?.[column]?.value;
      return value === undefined || (typeof value === 'object' && value !== null) ? null : value;
    },
  };

  it('사칙연산·괄호·퍼센트·연결·비교를 계산한다', () => {
    expect(evaluateFormula('1+2*3', context).value).toBe(7);
    expect(evaluateFormula('(1+2)*3', context).value).toBe(9);
    expect(evaluateFormula('2^3', context).value).toBe(8);
    expect(evaluateFormula('50%', context).value).toBe(0.5);
    expect(evaluateFormula('"가"&"나"', context).value).toBe('가나');
    expect(evaluateFormula('3>2', context).value).toBe(true);
    expect(evaluateFormula('3<>3', context).value).toBe(false);
    expect(evaluateFormula('=1+1', context).value).toBe(2);
  });

  it('시트 범위와 함수를 계산한다', () => {
    const sheet = sample().sheets[0];
    if (sheet === undefined) throw new Error('샘플 시트 없음');
    const ctx = createSheetContext(sheet);
    expect(evaluateFormula('SUM(B2:B3)', ctx).value).toBe(5);
    expect(evaluateFormula('SUM(B2:C3)', ctx).value).toBe(1_505);
    expect(evaluateFormula('AVERAGE(B2:B3)', ctx).value).toBe(2.5);
    expect(evaluateFormula('MAX(B2:C3)', ctx).value).toBe(1_000);
    expect(evaluateFormula('COUNT(B2:C3)', ctx).value).toBe(4);
    expect(evaluateFormula('ROUND(10/3, 2)', ctx).value).toBe(3.33);
    // 수식 셀(금액)도 재귀 계산된다.
    expect(evaluateFormula('SUM(D2:D3)', ctx).value).toBe(3_500);
  });

  it('지원하지 않는 함수·0 나눗셈·순환 참조를 구분한다', () => {
    expect(evaluateFormula('VLOOKUP(1,A1:B2,2)', context).error).toBe('unsupported');
    expect(evaluateFormula('1/0', context).error).toBe('div0');
    const circular: Workbook = {
      meta: {},
      sheets: [{ name: 'C', rows: [[{ value: { formula: 'B1' } }, { value: { formula: 'A1' } }]] }],
    };
    const sheet = circular.sheets[0];
    if (sheet === undefined) throw new Error('시트 없음');
    const result = evaluateCell(sheet, 0, 0);
    expect(result.error).toBe('circular');
  });

  it('공유 수식 오프셋을 상대 참조만 이동한다', () => {
    expect(translateFormula('A1+$B$2+C$3+$D4', 1, 1)).toBe('B2+$B$2+D$3+$D5');
    expect(translateFormula('SUM(A1:A3)', 2, 0)).toBe('SUM(A3:A5)');
  });

  it('저장 전 캐시 결과를 다시 계산한다(원본 불변)', () => {
    const model = sample();
    const recalculated = recalculateWorkbook(model);
    expect(recalculated.sheets[0]?.rows[1]?.[3]?.value).toEqual({ formula: 'B2*C2', result: 2_000 });
    expect(model.sheets[0]?.rows[1]?.[3]?.value).toEqual({ formula: 'B2*C2' });
  });
});

describe('B104 — 내보내기와 자기 검증', () => {
  it('저장 → 형식 검증 → 재개방 비교까지 통과한다', async () => {
    const model = sample();
    const report = await exportWorkbook(model, { fileName: 'sample.xlsx' });
    expect(report.verified).toBe(true);
    expect(report.diffs).toEqual([]);
    expect(report.probe.format).toBe('xlsx');
    expect(report.probe.mainPart).toBe('xl/workbook.xml');
    expect(report.byteLength).toBe(report.bytes.byteLength);
    expect(report.partNames).toContain('xl/worksheets/sheet1.xml');
    expect(report.summary.formulas).toBe(2);
    // 파일명은 제목에서 만든다.
    expect(exportFileName(model)).toBe('샘플.xlsx');
    expect(exportFileName({ ...model, meta: { title: 'a/b:c' } })).toBe('a b c.xlsx');
  });

  it('메모는 저장하지 않고 경고로 알린다', async () => {
    const model = sample();
    const sheet = model.sheets[0];
    if (sheet === undefined) throw new Error('시트 없음');
    const rows = sheet.rows.map((row, rowIndex) =>
      rowIndex === 0 ? row.map((cell, column) => (column === 0 ? { ...cell, note: '메모' } : cell)) : row,
    );
    const withNote: Workbook = { meta: model.meta, sheets: [{ ...sheet, rows }] };
    const report = await exportWorkbook(withNote);
    expect(report.warnings.join(' ')).toContain('메모');
    expect(report.verified).toBe(true);
  });

  it('쓸 수 없는 워크북은 실패하고 원본을 유지한다', async () => {
    const broken: Workbook = { meta: { title: '빈' }, sheets: [] };
    await expect(exportWorkbook(broken)).rejects.toBeInstanceOf(WorkbookExportError);
    await expect(exportWorkbook(broken)).rejects.toMatchObject({ stage: 'write' });
    expect(broken.sheets).toEqual([]);
  });

  it('열기 실패는 원인 코드로 구분된다', async () => {
    // WO-0004B — 열기 실패 코드는 계약 오류 코드(INVALID_PACKAGE 등)로 정규화된다.
    await expect(openWorkbook(new Uint8Array([1, 2, 3]), 'bad.xlsx')).rejects.toMatchObject({
      code: 'INVALID_PACKAGE',
    });
    const bytes = writeXlsxBrowser(sample());
    await expect(openWorkbook(new Uint8Array(0), 'empty.xlsx')).rejects.toBeInstanceOf(WorkbookOpenError);
    await expect(openWorkbook(bytes, 'sample.docx')).rejects.toMatchObject({ code: 'extension-mismatch' });
  });

  it('열기 → 편집 → 저장 → 재개방 값이 이어진다', async () => {
    const bytes = writeXlsxBrowser(sample());
    const opened = await openWorkbook(bytes, 'sample.xlsx');
    const edited = setCellInput(opened.workbook, '매출', 'B2', '10').workbook;
    const report = await exportWorkbook(edited, { fileName: 'edited.xlsx' });
    const reopened = await readXlsxBrowser(report.bytes);
    expect(getCell(reopened, '매출', 'B2')?.value).toBe(10);
    expect(getCell(reopened, '매출', 'D2')?.value).toEqual({ formula: 'B2*C2', result: 10_000 });
    expect(reopened.sheets[0]?.name).toBe('매출');
  });
});

describe('B105 — 명령 실행 결과 구조', () => {
  const deterministic = (): { context: { workbook: Workbook; fileName: string; currentSheet: string; now: () => number; nextId: () => string } } => {
    let tick = 0;
    let id = 0;
    return {
      context: {
        workbook: sample(),
        fileName: 'sample.xlsx',
        currentSheet: '매출',
        now: () => {
          tick += 5;
          return 1_766_000_000_000 + tick;
        },
        nextId: () => {
          id += 1;
          return `cmd-${id}`;
        },
      },
    };
  };

  it('모든 명령에 이름·설명·파라미터가 있다', () => {
    expect(COMMAND_SPECS.length).toBeGreaterThanOrEqual(8);
    for (const spec of COMMAND_SPECS) {
      expect(spec.name).toMatch(/^[a-z][a-z-]+$/);
      expect(spec.label.length).toBeGreaterThan(0);
      expect(spec.description.length).toBeGreaterThan(0);
    }
  });

  it('성공 결과는 공용 구조(id·status·duration·data)를 채운다', async () => {
    const { context } = deterministic();
    const outcome = await runCommand('list-sheets', {}, context);
    expect(outcome.result.id).toBe('cmd-1');
    expect(outcome.result.status).toBe('ok');
    expect(outcome.result.durationMs).toBe(5);
    expect(outcome.result.startedAt).toBe(new Date(1_766_000_000_005).toISOString());
    const sheets = outcome.result.data['sheets'] as Array<{ name: string; formulas: number }>;
    expect(sheets[0]).toMatchObject({ name: '매출', formulas: 2 });
    expect(outcome.workbook).toBeUndefined();
  });

  it('셀 쓰기 명령은 새 워크북과 변경 전후 값을 돌려준다', async () => {
    const { context } = deterministic();
    const outcome = await runCommand('write-cell', { sheet: '매출', cell: 'B2', value: '7' }, context);
    expect(outcome.result.status).toBe('ok');
    expect(outcome.result.data['previous']).toBe(2);
    expect(outcome.result.data['value']).toBe(7);
    expect(outcome.workbook).toBeDefined();
    expect(outcome.result.data['summary']).toBeUndefined();
  });

  it('내보내기 명령은 아티팩트와 검증 결과를 남긴다', async () => {
    const { context } = deterministic();
    const outcome = await runCommand('export-xlsx', {}, context);
    expect(outcome.result.status).toBe('ok');
    expect(outcome.artifacts).toHaveLength(1);
    expect(outcome.artifacts[0]?.fileName).toBe('sample.xlsx');
    expect(outcome.artifacts[0]?.mediaType).toContain('spreadsheetml');
    expect(outcome.result.data['verified']).toBe(true);
    expect(outcome.result.data['diffs']).toEqual([]);
    expect(outcome.result.data['partNames']).toContain('xl/worksheets/sheet1.xml');
  });

  it('실패는 status=error와 error.code로 남고 예외를 던지지 않는다', async () => {
    const { context } = deterministic();
    const missing = await runCommand('read-cell', { sheet: '없는시트', cell: 'A1' }, context);
    expect(missing.result.status).toBe('error');
    expect(missing.result.error?.code).toBe('no-sheet');
    const unknown = await runCommand('없는명령', {}, context);
    expect(unknown.result.status).toBe('error');
    expect(unknown.result.error?.code).toBe('unknown-command');
    const badCell = await runCommand('write-cell', { cell: '???', value: '1' }, context);
    expect(badCell.result.status).toBe('error');
  });

  it('결과 데이터는 JSON 직렬화 가능하다', async () => {
    const { context } = deterministic();
    for (const spec of COMMAND_SPECS) {
      const outcome = await runCommand(spec.name, {}, context);
      expect(() => JSON.stringify(outcome.result)).not.toThrow();
    }
  });

  it('벤치 명령은 지정한 행 수만큼 왕복한다', async () => {
    const { context } = deterministic();
    const outcome = await runCommand('bench-write-read', { rows: '300' }, context);
    expect(outcome.result.status).toBe('ok');
    expect(outcome.result.data['parsedRows']).toBe(301);
    expect(outcome.result.data['byteLength']).toBeGreaterThan(1_000);
  });
});

describe('B102 — 워크북 요약', () => {
  it('요약 통계가 편집을 따라간다', () => {
    const next = setCellInput(sample(), '매출', 'A4', '합계').workbook;
    expect(workbookSummary(next)).toMatchObject({ sheets: 1, formulas: 2 });
    expect(workbookSummary(next).cells).toBeGreaterThan(workbookSummary(sample()).cells);
  });
});
