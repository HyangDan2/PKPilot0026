/**
 * R1.3 Gate 2 핀셋 — XLSX `structure-shift.ts` 수식 참조 토큰 경계·시트 참조·미지원 참조 회귀.
 *
 *  - 함수 이름(`LOG10(`, `LOG2(`, `DEC2BIN(` …)의 뒤쪽 토큰 경계가 잘려 셀 주소로 오해석되지 않는다.
 *  - 한글 시트명(따옴표/비따옴표)·공백 포함 따옴표 시트명·다른 시트 참조는 안전하게 해석한다.
 *  - 외부/3D/구조화 참조 등 안전하게 해석할 수 없는 참조는 문서를 바꾸지 않고 명시 거절한다.
 */
import { describe, expect, it } from 'vitest';

import { createWorkbook, writeXlsxBrowser, type Workbook } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';

import { StructureShiftError, transformFormulaReferences } from '../src/browser/structure-shift.js';

interface ShiftOptions {
  readonly target: string;
  readonly context: string;
  readonly axis?: 'rows' | 'cols';
  readonly op?: 'insert' | 'delete';
  readonly at0?: number;
  readonly count?: number;
}

function shift(formula: string, options: ShiftOptions): string {
  return transformFormulaReferences(formula, {
    targetSheet: options.target,
    contextSheet: options.context,
    axis: options.axis ?? 'rows',
    op: options.op ?? 'insert',
    at0: options.at0 ?? 0,
    count: options.count ?? 1,
  });
}

function shiftError(formula: string, options: ShiftOptions): StructureShiftError {
  try {
    shift(formula, options);
  } catch (error) {
    if (error instanceof StructureShiftError) return error;
    throw error;
  }
  throw new Error(`StructureShiftError가 던져지지 않았다: ${formula}`);
}

const DATA: ShiftOptions = { target: 'Data', context: 'Data' };

describe('R1.3 핀셋 — 수식 함수명 보존(토큰 경계 회귀)', () => {
  it('LOG10(A1)의 LOG10은 셀 주소로 오해석되지 않고 함수명이 그대로 남는다', () => {
    expect(shift('LOG10(A1)', DATA)).toBe('LOG10(A2)');
    expect(shift('LOG10($A$1)', DATA)).toBe('LOG10($A$2)');
    expect(shift('LOG10(A1)+LOG10(B2)', DATA)).toBe('LOG10(A2)+LOG10(B3)');
  });

  it('LOG2·ATAN2·BASE64·SINH·DEC2BIN 등 뒤가 (로 이어지는 식별자는 함수명이 보존된다', () => {
    expect(shift('LOG2(A1)', DATA)).toBe('LOG2(A2)');
    expect(shift('ATAN2(A1,B1)', DATA)).toBe('ATAN2(A2,B2)');
    expect(shift('BASE64(A1)', DATA)).toBe('BASE64(A2)');
    expect(shift('SINH(A1)', DATA)).toBe('SINH(A2)');
    expect(shift('DEC2BIN(A1,8)', DATA)).toBe('DEC2BIN(A2,8)');
    expect(shift('SUM(LOG10(A1),LOG2(B1))', DATA)).toBe('SUM(LOG10(A2),LOG2(B2))');
  });

  it('시트 한정 함수 호출(Data!LOG10(A1))에서도 함수명이 보존된다', () => {
    expect(shift('Data!LOG10(A1)', DATA)).toBe('Data!LOG10(A2)');
    expect(shift("'Data'!LOG2(A1)", DATA)).toBe("'Data'!LOG2(A2)");
  });

  it('문자열 리터럴 안의 참조 비슷한 텍스트와 셀 참조 토큰 뒤쪽 경계(식별자 문자)는 변하지 않는다', () => {
    expect(shift('"LOG10(A1)"', DATA)).toBe('"LOG10(A1)"');
    expect(shift('IF(A1>0,"A1",B1)', DATA)).toBe('IF(A2>0,"A1",B2)');
    // A1 뒤에 식별자 문자가 이어지면(토큰 경계 아님) 셀 주소가 아니다.
    expect(shift('A1_NAME', DATA)).toBe('A1_NAME');
    expect(shift('A1.B2', DATA)).toBe('A1.B2');
  });

  it('정상 셀·범위·절대 참조는 그대로 이동한다', () => {
    expect(shift('A1', DATA)).toBe('A2');
    expect(shift('$A$1', DATA)).toBe('$A$2');
    expect(shift('SUM(A1:B2)', DATA)).toBe('SUM(A2:B3)');
    expect(shift('A1+$B$2', DATA)).toBe('A2+$B$3');
  });

  it('#REF!가 섞인 수식도 다시 안전하게 통과한다', () => {
    expect(shift('#REF!', DATA)).toBe('#REF!');
    expect(shift('SUM(#REF!,A1)', DATA)).toBe('SUM(#REF!,A2)');
  });
});

describe('R1.3 핀셋 — 한글·공백·따옴표 시트 참조와 다른 시트 참조', () => {
  it('따옴표로 감싼 공백/한글 시트명 참조를 이동한다', () => {
    const options: ShiftOptions = { target: '매출 요약', context: '요약', at0: 1, count: 1 };
    expect(shift("'매출 요약'!B2", options)).toBe("'매출 요약'!B3");
    expect(shift("SUM('매출 요약'!B2:B3)", options)).toBe("SUM('매출 요약'!B3:B4)");
    expect(shift('B2+1', options)).toBe('B2+1'); // 다른 시트의 비한정 참조는 그대로
  });

  it('비따옴표 한글 시트명 참조도 안전하게 해석한다', () => {
    const options: ShiftOptions = { target: '매출', context: '요약', at0: 1, count: 1 };
    expect(shift('매출!B2', options)).toBe('매출!B3');
    expect(shift('매출!B2+요약!B2', options)).toBe('매출!B3+요약!B2');
  });

  it('다른 시트 참조는 대상 시트가 아니면 변하지 않는다', () => {
    const options: ShiftOptions = { target: '매출', context: '요약', at0: 1, count: 1 };
    expect(shift('Other!B2', options)).toBe('Other!B2');
    expect(shift("'Other Sheet'!B2:B3", options)).toBe("'Other Sheet'!B2:B3");
  });

  it("따옴표 이스케이프가 있는 시트명(O''Brien)을 해석한다", () => {
    const options: ShiftOptions = { target: "O'Brien", context: '요약', at0: 0, count: 1 };
    expect(shift("'O''Brien'!A1", options)).toBe("'O''Brien'!A2");
  });
});

describe('R1.3 핀셋 — 안전하게 해석할 수 없는 참조는 무변경 + 명시 거절', () => {
  it('외부 통합 문서 참조는 StructureShiftError(unsupported-feature)로 거절한다', () => {
    for (const formula of ['[1]Sheet1!A1', "'[Book1.xlsx]Data'!A1", '[Book1.xlsx]Data!A1']) {
      const error = shiftError(formula, DATA);
      expect(error.code).toBe('unsupported-feature');
    }
  });

  it('3D 참조(시트 범위)는 거절한다', () => {
    for (const formula of ['Sheet1:Sheet3!A1', "SUM('Sheet 1:Sheet 3'!A1:B2)", 'Data:Other!A1']) {
      const error = shiftError(formula, DATA);
      expect(error.code).toBe('unsupported-feature');
    }
  });

  it('구조화 참조(표)는 거절한다', () => {
    for (const formula of ['SUM(Table1[Amount])', 'Table1[[#This Row],[Qty]]']) {
      const error = shiftError(formula, DATA);
      expect(error.code).toBe('unsupported-feature');
    }
  });

  it('해석할 수 없는 시트 접두사(닫히지 않은 따옴표 등)는 거절한다', () => {
    const error = shiftError("'매출!A1", DATA);
    expect(error.code).toBe('unsupported-feature');
  });
});

function unsupportedWorkbook(): Workbook {
  return createWorkbook({
    sheets: [
      {
        name: 'Data',
        rows: [
          [{ value: 'x' }, { value: { formula: '[1]Sheet1!A1' } }],
          [{ value: 'y' }, { value: { formula: 'SUM(Table1[Amount])' } }],
          [{ value: 'z' }, { value: { formula: "Sheet1:Sheet3!A1" } }],
        ],
      },
      {
        name: 'Other',
        rows: [[{ value: 'o' }, { value: { formula: 'SUM(Data!B1:B3)' } }]],
      },
    ],
  });
}

describe('R1.3 핀셋 — 세션 경유 거절·실제 OOXML save/reopen 보존', () => {
  it('미지원 참조 수식이 워크북에 있으면 rows.insert가 UNSUPPORTED_FEATURE로 거절되고 문서는 변하지 않는다', async () => {
    const input = writeXlsxBrowser(unsupportedWorkbook());
    const doc = XlsxDocument.open(input, { documentId: 'r13-ref-unsupported' });
    const revisionBefore = doc.revision.revision;
    const result = await doc.execute({
      functionId: 'xlsx.rows.insert',
      request: { sheet: 'Data', at: 2, count: 1 },
    });
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(result.error.details).toMatchObject({ reason: 'unsupported-formula-reference' });
      expect(result.error.message).toContain('참조');
    }
    expect(doc.revision.revision).toBe(revisionBefore);
  });

  it('함수명·한글 시트 참조·비대상 참조가 실제 저장→재개방에서 보존된다', async () => {
    const workbook = createWorkbook({
      sheets: [
        {
          name: '매출 요약',
          rows: [
            [{ value: 1 }, { value: 10 }, { value: { formula: 'LOG10(B1)+A1' } }],
            [{ value: 2 }, { value: 20 }, { value: { formula: 'LOG2(B2)' } }],
            [{ value: 3 }, { value: 30 }, { value: { formula: 'SUM(B1:B2)' } }],
          ],
        },
        {
          name: '요약',
          rows: [
            [{ value: 'x' }, { value: { formula: "LOG10('매출 요약'!B1)+Other!A1" } }],
            [{ value: 'y' }, { value: { formula: "SUM('매출 요약'!B1:B2)" } }],
          ],
        },
      ],
    });
    const doc = XlsxDocument.open(writeXlsxBrowser(workbook), { documentId: 'r13-ref-reopen' });
    const inserted = await doc.execute({
      functionId: 'xlsx.rows.insert',
      request: { sheet: '매출 요약', at: 1, count: 1 },
    });
    expect(inserted.ok).toBe(true);

    const reopened = XlsxDocument.open(await doc.export(), { documentId: 'r13-ref-reopen2' });
    expect(reopened.validate().ok).toBe(true);
    const readRows = async (sheet: string): Promise<string[][]> => {
      const read = await reopened.execute<{ rows: Array<Array<{ kind: string; formula?: string }>> }>({
        functionId: 'xlsx.sheet.read',
        request: { sheet },
      });
      if (!read.ok) throw new Error('read failed');
      return read.value.rows.map((row) => row.map((cell) => (cell.kind === 'formula' ? `=${cell.formula}` : String(cell.kind))));
    };
    const data = await readRows('매출 요약');
    expect(data[1]![2]).toBe('=LOG10(B2)+A2');
    expect(data[2]![2]).toBe('=LOG2(B3)');
    expect(data[3]![2]).toBe('=SUM(B2:B3)');
    const summary = await readRows('요약');
    expect(summary[0]![1]).toBe("=LOG10('매출 요약'!B2)+Other!A1"); // 다른 시트 참조는 그대로
    expect(summary[1]![1]).toBe("=SUM('매출 요약'!B2:B3)");
  });
});
