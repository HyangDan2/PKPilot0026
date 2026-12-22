/**
 * R1.3 Contract v1.3.0 — XLSX 행·열 삽입/삭제 회귀 테스트(WO-R13-A).
 *
 * save/reopen 실검증: export 바이트를 다시 열어 모델·파트 XML을 단언한다.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { createWorkbook, type Workbook } from '@pkpilot0026/xlsx';
import { writeXlsxBrowser } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import { unzipMap } from '@pkpilot0026/opc';

const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

function fixtureWorkbook(): Workbook {
  return createWorkbook({
    sheets: [
      {
        name: 'Data',
        rows: [
          [{ value: 'Name' }, { value: 'Qty' }, { value: 'Total' }],
          [{ value: 'Apple' }, { value: 3 }, { value: { formula: 'B2*2' } }],
          [{ value: 'Banana' }, { value: 4 }, { value: { formula: 'B3*2' } }],
          [{ value: 'Sum' }, { value: { formula: 'SUM(B2:B3)' } }, { value: null }],
          [{ value: 'note' }, { value: null }, { value: null }],
        ],
        merges: ['A5:B5'],
      },
      {
        name: 'Summary',
        rows: [
          [{ value: 'grand' }, { value: { formula: 'SUM(Data!B2:B3)' } }],
          [{ value: 'first' }, { value: { formula: 'Data!C2' } }],
        ],
      },
    ],
  });
}

async function cellsOf(doc: XlsxDocument, sheet: string): Promise<string[][]> {
  const read = await doc.execute<{ rows: Array<Array<{ kind: string; value?: unknown; formula?: string }>> }>({
    functionId: 'xlsx.sheet.read',
    request: { sheet },
  });
  expect(read.ok).toBe(true);
  if (!read.ok) throw new Error('read failed');
  return read.value.rows.map((row) =>
    row.map((cell) => {
      if (cell.kind === 'formula') return `=${cell.formula}`;
      if (cell.kind === 'empty') return '';
      return String(cell.value ?? '');
    }),
  );
}

describe('R1.3 XLSX 행·열 삽입/삭제 — 참조·수식·병합 정합 save/reopen', () => {
  it('행 삽입: 셀·수식·병합·다른 시트 참조가 함께 이동하고 재개방에서 유지된다', async () => {
    const bytes = writeXlsxBrowser(fixtureWorkbook());
    const doc = XlsxDocument.open(bytes, { documentId: 'r13-rows-insert' });
    const result = await doc.execute<{
      kind: string;
      op: string;
      at: number;
      count: number;
      formulaCells: number;
      merges: number;
      changedParts: string[];
    }>({ functionId: 'xlsx.rows.insert', request: { sheet: 'Data', at: 2, count: 1 } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value).toMatchObject({ sheet: 'Data', kind: 'rows', op: 'insert', at: 2, count: 1, merges: 1 });
    expect(result.value.formulaCells).toBeGreaterThanOrEqual(3);
    expect(result.value.changedParts).toContain('xl/worksheets/sheet1.xml');
    expect(result.value.changedParts).toContain('xl/worksheets/sheet2.xml');

    const exported = await doc.export();
    const reopened = XlsxDocument.open(exported, { documentId: 'r13-rows-insert-reopen' });
    expect(reopened.validate().ok).toBe(true);

    const data = await cellsOf(reopened, 'Data');
    expect(data[0]).toEqual(['Name', 'Qty', 'Total']);
    expect(data[1]).toEqual(['', '', '']);
    expect(data[2]).toEqual(['Apple', '3', '=B3*2']);
    expect(data[3]).toEqual(['Banana', '4', '=B4*2']);
    expect(data[4]![0]).toBe('Sum');
    expect(data[4]![1]).toBe('=SUM(B3:B4)');

    const summary = await cellsOf(reopened, 'Summary');
    expect(summary[0]![1]).toBe('=SUM(Data!B3:B4)');
    expect(summary[1]![1]).toBe('=Data!C3');

    const sheet1 = text(unzipMap(exported).get('xl/worksheets/sheet1.xml')!);
    expect(sheet1).toContain('ref="A6:B6"');
    const sheet2 = text(unzipMap(exported).get('xl/worksheets/sheet2.xml')!);
    expect(sheet2).toContain('SUM(Data!B3:B4)');
  });

  it('행 삭제: 삭제 구간 참조는 #REF!, 걸친 범위는 축소되고 재개방에서 유지된다', async () => {
    const workbook = createWorkbook({
      sheets: [
        {
          name: 'S',
          rows: [
            [{ value: 10 }, { value: { formula: 'A2' } }],
            [{ value: 20 }, { value: { formula: 'A1+A3' } }],
            [{ value: 30 }, { value: null }],
            [{ value: { formula: 'SUM(A1:A3)' } }, { value: null }],
          ],
        },
      ],
    });
    const doc = XlsxDocument.open(writeXlsxBrowser(workbook), { documentId: 'r13-rows-delete' });
    const result = await doc.execute<{ removedCells: number; formulaCells: number; changedParts: string[] }>({
      functionId: 'xlsx.rows.delete',
      request: { sheet: 'S', at: 2, count: 1 },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.removedCells).toBeGreaterThanOrEqual(2);
    expect(result.value.formulaCells).toBeGreaterThanOrEqual(2);

    const reopened = XlsxDocument.open(await doc.export(), { documentId: 'r13-rows-delete-reopen' });
    expect(reopened.validate().ok).toBe(true);
    const rows = await cellsOf(reopened, 'S');
    expect(rows[0]).toEqual(['10', '=#REF!']); // 삭제된 행을 가리키던 단일 참조는 #REF!로 바뀐다
    expect(rows[1]![0]).toBe('30');
    expect(rows[1]![1]).toBe(''); // 삭제된 행의 수식은 함께 사라진다
    expect(rows[2]![0]).toBe('=SUM(A1:A2)');
  });

  it('열 삽입·삭제: 셀 이동과 수식 참조가 열 단위로 정합한다', async () => {
    const workbook = createWorkbook({
      sheets: [
        {
          name: 'T',
          rows: [
            [{ value: 2 }, { value: 5 }, { value: { formula: 'A1+B1' } }],
            [{ value: 7 }, { value: 9 }, { value: { formula: 'SUM(A1:B2)' } }],
          ],
        },
      ],
    });
    const doc = XlsxDocument.open(writeXlsxBrowser(workbook), { documentId: 'r13-cols' });
    const inserted = await doc.execute<{ kind: string; op: string; formulaCells: number }>({
      functionId: 'xlsx.cols.insert',
      request: { sheet: 'T', at: 2, count: 1 },
    });
    expect(inserted.ok).toBe(true);
    if (!inserted.ok) return;
    expect(inserted.value).toMatchObject({ kind: 'cols', op: 'insert' });
    let rows = await cellsOf(doc, 'T');
    expect(rows[0]).toEqual(['2', '', '5', '=A1+C1']);
    expect(rows[1]![0]).toBe('7');
    expect(rows[1]![1]).toBe('');
    expect(rows[1]![3]).toBe('=SUM(A1:C2)');

    const deleted = await doc.execute({ functionId: 'xlsx.cols.delete', request: { sheet: 'T', at: 2, count: 1 } });
    expect(deleted.ok).toBe(true);
    const reopened = XlsxDocument.open(await doc.export(), { documentId: 'r13-cols-reopen' });
    expect(reopened.validate().ok).toBe(true);
    rows = await cellsOf(reopened, 'T');
    expect(rows[0]).toEqual(['2', '5', '=A1+B1']);
    expect(rows[1]![2]).toBe('=SUM(A1:B2)');
  });

  it('안전 왕복 불가(조건부 서식·표 등 보존 블록)는 UNSUPPORTED_FEATURE로 거시 거부하고 문서를 바꾸지 않는다', async () => {
    const advanced = new Uint8Array(
      readFileSync(fileURLToPath(new URL('../../../fixtures/xlsx/advanced-workbook.xlsx', import.meta.url))),
    );
    const doc = XlsxDocument.open(advanced, { documentId: 'r13-guard' });
    const listed = await doc.execute<{ sheets: Array<{ sheet: string }> }>({ functionId: 'xlsx.sheet.list', request: {} });
    expect(listed.ok).toBe(true);
    if (!listed.ok) return;
    const revisionBefore = doc.revision.revision;
    // advanced-workbook의 어느 시트든 표/조건부 서식/유효성 검사 중 하나는 있다 — 있으면 거부되어야 한다.
    let rejected = 0;
    let accepted = 0;
    for (const entry of listed.value.sheets) {
      const attempt = await doc.execute({
        functionId: 'xlsx.rows.insert',
        request: { sheet: entry.sheet, at: 2, count: 1 },
      });
      if (attempt.ok) accepted += 1;
      else {
        expect(attempt.error.code).toBe('UNSUPPORTED_FEATURE');
        rejected += 1;
      }
    }
    expect(rejected).toBeGreaterThan(0);
    if (accepted === 0) expect(doc.revision.revision).toBe(revisionBefore);
  });

  it('대표 소형 픽스처(fixtures/xlsx/r13-structure-small.xlsx)를 열어 행 삽입을 왕복한다', async () => {
    const bytes = new Uint8Array(
      readFileSync(fileURLToPath(new URL('../../../fixtures/xlsx/r13-structure-small.xlsx', import.meta.url))),
    );
    const doc = XlsxDocument.open(bytes, { documentId: 'r13-fixture' });
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: 'Data', at: 2 } });
    expect(inserted.ok).toBe(true);
    const reopened = XlsxDocument.open(await doc.export(), { documentId: 'r13-fixture-reopen' });
    expect(reopened.validate().ok).toBe(true);
    const rows = await cellsOf(reopened, 'Data');
    expect(rows[2]).toEqual(['Apple', '3', '=B3*2']);
    expect(rows[4]![1]).toBe('=SUM(B3:B4)');
    const summary = await cellsOf(reopened, 'Summary');
    expect(summary[0]![1]).toBe('=SUM(Data!B3:B4)');
  });

  it('스키마 위반(at=0)은 INVALID_REQUEST이고 문서는 변하지 않는다', async () => {
    const doc = XlsxDocument.open(writeXlsxBrowser(fixtureWorkbook()), { documentId: 'r13-schema' });
    const before = doc.revision.revision;
    const bad = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: 'Data', at: 0 } });
    expect(bad.ok).toBe(false);
    if (!bad.ok) expect(bad.error.code).toBe('INVALID_REQUEST');
    expect(doc.revision.revision).toBe(before);
  });

  it('행 이동 뒤 미편집 셀 서식·비대상 시트 파트·비대상 참조가 보존된다(save/reopen)', async () => {
    const workbook = createWorkbook({
      sheets: [
        {
          name: 'Data',
          rows: [
            [
              { value: 'head', style: { bold: true, fontFamily: 'Georgia', fontSizePt: 13, fill: '#FFEEDD', border: { top: 'thin', right: 'thin', bottom: 'thin', left: 'thin', color: '#111111' } } },
              { value: 10 },
              { value: { formula: 'SUM(B1:B2)' } },
            ],
            [{ value: 'row2', style: { italic: true, numFmt: '#,##0.00' } }, { value: 20 }, { value: { formula: 'B2*2' } }],
            [{ value: 'row3' }, { value: 30 }, { value: { formula: 'B3+1' } }],
          ],
        },
        {
          name: 'Summary',
          rows: [
            [{ value: 'total' }, { value: { formula: 'SUM(Data!B1:B2)' } }],
            [{ value: 5 }, { value: { formula: 'A2*2' } }],
          ],
        },
        {
          name: 'Notes',
          rows: [
            [{ value: 'local only', style: { fill: '#ABCDEF' } }, { value: { formula: 'B2*10' } }],
            [{ value: 7 }, { value: { formula: 'A2+1' } }],
          ],
        },
      ],
    });
    const input = writeXlsxBrowser(workbook);
    const beforeParts = unzipMap(input);
    const doc = XlsxDocument.open(input, { documentId: 'r13-preserve-parts' });
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: 'Data', at: 2, count: 1 } });
    expect(inserted.ok).toBe(true);
    const out = await doc.export();
    const afterParts = unzipMap(out);
    const reopened = XlsxDocument.open(out, { documentId: 'r13-preserve-parts-reopen' });
    expect(reopened.validate().ok).toBe(true);

    // 대상 시트(Data)와 대상 시트를 참조하는 Summary만 바뀐다 — Notes·styles·theme 등은 바이트 동일.
    const changed: string[] = [];
    for (const [name, bytes] of beforeParts) {
      const other = afterParts.get(name);
      if (other === undefined || sha256(bytes) !== sha256(other)) changed.push(name);
    }
    for (const name of afterParts.keys()) if (!beforeParts.has(name)) changed.push(name);
    expect(changed.sort()).toEqual(['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']);
    expect(afterParts.get('xl/worksheets/sheet3.xml')!.byteLength).toBe(beforeParts.get('xl/worksheets/sheet3.xml')!.byteLength);
    expect(sha256(afterParts.get('xl/styles.xml')!)).toBe(sha256(beforeParts.get('xl/styles.xml')!));

    // 미편집 서식이 그대로 — 1행 헤드 스타일 및 2행에서 3행으로 밀린 행 스타일.
    const data = reopened.model().sheets[0]!;
    expect(data.rows[0]?.[0]?.style).toEqual({
      bold: true,
      fill: '#FFEEDD',
      fontFamily: 'Georgia',
      fontSizePt: 13,
      border: { top: 'thin', right: 'thin', bottom: 'thin', left: 'thin', color: '#111111' },
    });
    expect(data.rows[1]?.[0]?.value).toBeNull();
    expect(data.rows[2]?.[0]?.value).toBe('row2');
    expect(data.rows[2]?.[0]?.style).toEqual({ italic: true, numFmt: '#,##0.00' });

    // 참조: Data!B1:B2 → B1:B3(행 삽입으로 범위 확장), Summary 로컬 A2*2는 그대로, Notes는 통째로 그대로.
    const read = async (sheet: string): Promise<string[][]> => {
      const view = await reopened.execute<{ rows: Array<Array<{ kind: string; value?: unknown; formula?: string }>> }>(
        { functionId: 'xlsx.sheet.read', request: { sheet } },
      );
      if (!view.ok) throw new Error('read failed');
      return view.value.rows.map((row) =>
        row.map((cell) => (cell.kind === 'formula' ? `=${cell.formula}` : cell.kind === 'empty' ? '' : String(cell.value ?? ''))),
      );
    };
    const dataRows = await read('Data');
    expect(dataRows[0]![2]).toBe('=SUM(B1:B3)');
    expect(dataRows[2]![2]).toBe('=B3*2');
    expect(dataRows[3]![2]).toBe('=B4+1');
    const summary = await read('Summary');
    expect(summary[0]![1]).toBe('=SUM(Data!B1:B3)');
    expect(summary[1]![1]).toBe('=A2*2');
    const notes = await read('Notes');
    expect(notes[0]![1]).toBe('=B2*10');
    expect(notes[1]![1]).toBe('=A2+1');
  });

  it('undo/redo가 삽입 전·후 상태를 바이트 단위로 왕복한다', async () => {
    const input = writeXlsxBrowser(fixtureWorkbook());
    const doc = XlsxDocument.open(input, { documentId: 'r13-undo' });
    const before = doc.revision.revision;
    const applied = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: 'Data', at: 2 } });
    expect(applied.ok).toBe(true);
    const afterInsert = doc.revision.revision;
    expect(afterInsert).not.toBe(before);

    const undo = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'xlsx.history.undo', request: {} });
    expect(undo.ok).toBe(true);
    if (undo.ok) {
      expect(undo.value.ok).toBe(true);
      expect(undo.value.revisionAfter).toBe(before);
    }
    // 되돌린 뒤 내보낸 바이트는 입력 원본과 같다(No-op 보존).
    expect(sha256(await doc.export())).toBe(sha256(input));

    const redo = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'xlsx.history.redo', request: {} });
    expect(redo.ok).toBe(true);
    if (redo.ok) expect(redo.value.revisionAfter).toBe(afterInsert);
  });
});
