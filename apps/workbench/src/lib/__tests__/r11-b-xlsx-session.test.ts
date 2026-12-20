/**
 * R1.1 D-1 · D-7 — Workbench XLSX 계약 세션 어댑터 단위 테스트.
 *
 *  - 명령 패널·배치 패널의 명령 이름이 등록 함수(`xlsx.*`) 요청으로 옮겨지는지
 *  - 셀 입력 문자열이 계약 `CellValue`로 바뀌는지
 *  - 시트 복제가 계약 함수 조합(트랜잭션 1 Undo 단위)으로 같은 결과를 내는지
 *  - 실패한 트랜잭션 계획이 abort로 문서를 되돌리는지
 *  - 히스토리 힌트(mergeKey·breakChain)가 엔진 Undo 단위로 이어지는지(D-7)
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { createDemoWorkbook } from '@pkpilot0026/xlsx/demo';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import type { Workbook } from '@pkpilot0026/xlsx';

import {
  commandResultFromPlan,
  mapXlsxCommand,
  predictSheetName,
  runXlsxPlan,
  xlsxCellTargetRef,
  xlsxCellValueFromInput,
} from '../xlsx-session';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const BOOK = fixture('xlsx/browser-workbook.xlsx');

function modelWithSheet(): Workbook {
  return createDemoWorkbook();
}

describe('xlsxCellValueFromInput — 입력 문자열 → 계약 CellValue', () => {
  it('빈 값·숫자·불리언·텍스트·수식을 태그드 CellValue로 바꾼다', () => {
    expect(xlsxCellValueFromInput('')).toEqual({ kind: 'empty' });
    expect(xlsxCellValueFromInput('   ')).toEqual({ kind: 'empty' });
    expect(xlsxCellValueFromInput('12')).toEqual({ kind: 'number', value: 12 });
    expect(xlsxCellValueFromInput('-3.5')).toEqual({ kind: 'number', value: -3.5 });
    expect(xlsxCellValueFromInput('TRUE')).toEqual({ kind: 'boolean', value: true });
    expect(xlsxCellValueFromInput('false')).toEqual({ kind: 'boolean', value: false });
    expect(xlsxCellValueFromInput('셀값')).toEqual({ kind: 'string', value: '셀값' });
    // `=` 접두사는 parseCellInput이 정규화한다(엔진은 둘 다 받는다).
    expect(xlsxCellValueFromInput('=B2*C2')).toEqual({ kind: 'formula', formula: 'B2*C2' });
  });

  it('targetRef는 시트명과 대문자 주소로 만든다', () => {
    expect(xlsxCellTargetRef('요약', 'c4')).toBe('xlsx:요약!C4');
  });
});

describe('mapXlsxCommand — 편집 명령 10종이 계약 함수로 매핑된다', () => {
  it('write-cell → xlsx.cell.set', () => {
    const plan = mapXlsxCommand('write-cell', { cell: 'b3', value: '9' }, modelWithSheet(), 'Sheet1');
    expect(plan?.ops).toEqual([
      { functionId: 'xlsx.cell.set', request: { sheet: 'Sheet1', address: 'b3', value: { kind: 'number', value: 9 } } },
    ]);
    expect(plan?.label).toBe('셀 값 변경');
  });

  it('write-range → xlsx.range.set (단일 셀은 행렬 크기로 확장)', () => {
    const plan = mapXlsxCommand('write-range', { range: 'A1', values: '1\t2\n3\t4' }, modelWithSheet(), 'Sheet1');
    expect(plan?.ops[0]?.functionId).toBe('xlsx.range.set');
    expect(plan?.ops[0]?.request).toEqual({
      sheet: 'Sheet1',
      range: 'A1:B2',
      values: [
        [
          { kind: 'number', value: 1 },
          { kind: 'number', value: 2 },
        ],
        [
          { kind: 'number', value: 3 },
          { kind: 'number', value: 4 },
        ],
      ],
    });
  });

  it('clear-range의 keepStyle은 what으로 옮긴다', () => {
    const all = mapXlsxCommand('clear-range', { range: 'A1:B2', keepStyle: 'false' }, modelWithSheet(), 'Sheet1');
    const contents = mapXlsxCommand('clear-range', { range: 'A1:B2', keepStyle: 'true' }, modelWithSheet(), 'Sheet1');
    expect(all?.ops[0]?.request).toEqual({ sheet: 'Sheet1', range: 'A1:B2', what: 'all' });
    expect(contents?.ops[0]?.request).toEqual({ sheet: 'Sheet1', range: 'A1:B2', what: 'contents' });
  });

  it('style-range는 지정한 필드만 패치로 만든다(빈 패치는 오류)', () => {
    const plan = mapXlsxCommand(
      'style-range',
      { range: 'A1:B2', bold: 'true', fill: '#FFD966', italic: '', align: '' },
      modelWithSheet(),
      'Sheet1',
    );
    expect(plan?.ops[0]).toEqual({
      functionId: 'xlsx.range.style',
      request: { sheet: 'Sheet1', range: 'A1:B2', style: { bold: true, fill: '#FFD966' } },
    });
    expect(() => mapXlsxCommand('style-range', { range: 'A1:B2' }, modelWithSheet(), 'Sheet1')).toThrow(
      '적용할 서식을 하나 이상 지정하세요.',
    );
  });

  it('merge/unmerge/구조 명령이 각각 계약 함수로 간다', () => {
    const model = modelWithSheet();
    const first = model.sheets[0]?.name as string;
    expect(mapXlsxCommand('merge-cells', { range: 'A8:B8' }, model, first)?.ops[0]).toEqual({
      functionId: 'xlsx.range.merge',
      request: { sheet: first, range: 'A8:B8' },
    });
    expect(mapXlsxCommand('unmerge-cells', { range: 'A8:B8' }, model, first)?.ops[0]).toEqual({
      functionId: 'xlsx.range.unmerge',
      request: { sheet: first, range: 'A8:B8' },
    });
    expect(mapXlsxCommand('add-sheet', { name: '새 시트' }, model, first)?.ops[0]).toEqual({
      functionId: 'xlsx.sheet.add',
      request: { name: '새 시트' },
    });
    expect(mapXlsxCommand('rename-sheet', { sheet: first, name: ' 검증 시트 ' }, model, first)?.ops[0]).toEqual({
      functionId: 'xlsx.sheet.rename',
      request: { sheet: first, name: '검증 시트' },
    });
    expect(mapXlsxCommand('delete-sheet', { sheet: first }, model, first)?.ops[0]).toEqual({
      functionId: 'xlsx.sheet.remove',
      request: { sheet: first },
    });
    expect(() => mapXlsxCommand('rename-sheet', { sheet: first, name: '' }, model, first)).toThrow(
      '새 시트 이름을 입력하세요.',
    );
    expect(() => mapXlsxCommand('write-cell', { sheet: '없는시트', cell: 'A1', value: '1' }, model, first)).toThrow(
      '시트가 없습니다: 없는시트',
    );
  });

  it('읽기·패키지 파트 명령은 계약 매핑을 갖지 않는다(null → 기존 runCommand)', () => {
    for (const name of ['list-sheets', 'read-cell', 'read-range', 'probe-package', 'chart-title', 'table-update']) {
      expect(mapXlsxCommand(name, {}, modelWithSheet(), modelWithSheet().sheets[0]?.name ?? ''), name).toBeNull();
    }
  });
});

describe('시트 복제 — 계약 함수 조합(트랜잭션 1 Undo 단위)', () => {
  it('predictSheetName은 빈 이름·금지 문자·중복을 결정적으로 정리한다', () => {
    const model = modelWithSheet();
    const names = model.sheets.map((sheet) => sheet.name);
    expect(predictSheetName(model, '')).toBe('Sheet');
    expect(predictSheetName(model, 'a[b]:c')).toBe('a b  c');
    expect(predictSheetName(model, `${names[0]} 복사본`)).toBe(`${names[0]} 복사본`);
  });

  it('실제 문서에서 값·서식·병합이 복제되고 Undo 한 번으로 사라진다', async () => {
    const doc = XlsxDocument.open(BOOK);
    const source = doc.model().sheets[0];
    expect(source).toBeDefined();
    const sourceName = (source as NonNullable<typeof source>).name;
    const plan = mapXlsxCommand('duplicate-sheet', { sheet: sourceName, name: '복사본' }, doc.model(), sourceName);
    expect(plan).not.toBeNull();
    const outcome = await runXlsxPlan(doc, plan!, { label: '시트 복제', targetRef: `xlsx:sheet:${sourceName}` });
    expect(outcome.ok, JSON.stringify(outcome.error)).toBe(true);

    const added = doc.model().sheets.find((sheet) => sheet.name === '복사본');
    expect(added).toBeDefined();
    expect(added?.merges).toEqual(source?.merges);
    const sourceRows = source?.rows ?? [];
    for (let row = 0; row < sourceRows.length; row += 1) {
      for (let column = 0; column < (sourceRows[row]?.length ?? 0); column += 1) {
        const cell = sourceRows[row]?.[column];
        expect(added?.rows[row]?.[column]?.value ?? null, `${row}:${column}`).toEqual(cell?.value ?? null);
        expect(added?.rows[row]?.[column]?.style, `${row}:${column}`).toEqual(cell?.style);
      }
    }
    expect(doc.historyState().undoDepth).toBe(1);

    const undo = await doc.execute<{ ok: boolean }>({ functionId: 'xlsx.history.undo', request: {} });
    expect(undo.ok).toBe(true);
    if (undo.ok) expect(undo.value.ok).toBe(true);
    expect(doc.model().sheets.map((sheet) => sheet.name)).not.toContain('복사본');
  });

  it('계획 중간이 실패하면 abort로 시트 추가까지 되돌린다', async () => {
    const doc = XlsxDocument.open(BOOK);
    const before = doc.model().sheets.map((sheet) => sheet.name);
    const plan = mapXlsxCommand('add-sheet', { name: '새 시트' }, doc.model(), before[0] ?? '');
    expect(plan).not.toBeNull();
    const failing = {
      ...plan!,
      ops: [
        ...plan!.ops,
        { functionId: 'xlsx.range.set', request: { sheet: '없는시트', range: 'A1', values: [[{ kind: 'number', value: 1 }]] } },
      ],
    };
    const outcome = await runXlsxPlan(doc, failing, { label: '실패 계획', targetRef: 'xlsx:workbook' });
    expect(outcome.ok).toBe(false);
    expect(doc.model().sheets.map((sheet) => sheet.name)).toEqual(before);
    expect(doc.historyState().undoDepth).toBe(0);

    const result = commandResultFromPlan({
      name: 'duplicate-sheet',
      label: '시트 복제',
      startedAt: new Date().toISOString(),
      durationMs: 1,
      plan: failing,
      outcome,
    });
    expect(result.status).toBe('error');
    expect(result.error?.message.length).toBeGreaterThan(0);
  });
});

describe('D-7 — 히스토리 힌트(mergeKey·breakChain)와 엔진 Undo 단위', () => {
  it('같은 mergeKey 연속 편집은 한 단위로 병합되고, breakChain 뒤에는 새 단위가 된다', async () => {
    const doc = XlsxDocument.open(BOOK);
    const sheet = doc.model().sheets[0]?.name as string;
    const history = {
      label: '셀 값 변경',
      targetRef: xlsxCellTargetRef(sheet, 'H1'),
      mergeKey: `cell:${sheet}!H1`,
      coalesce: true,
      breakChain: true,
    };
    const set = (text: string, hint: typeof history) =>
      doc.execute({
        functionId: 'xlsx.cell.set',
        request: { sheet, address: 'H1', value: xlsxCellValueFromInput(text) },
        history: hint,
      });

    expect((await set('A', history)).ok).toBe(true);
    // 병합 체인 안의 두 번째 편집(breakChain 없음) → 같은 Undo 단위.
    expect((await set('AB', { ...history, breakChain: false })).ok).toBe(true);
    expect(doc.historyState().undoDepth).toBe(1);

    // 선택 변경 등 경계 뒤 첫 편집은 breakChain:true → 새 Undo 단위.
    expect((await set('ABC', { ...history, breakChain: true })).ok).toBe(true);
    expect(doc.historyState().undoDepth).toBe(2);

    // 저장 경계(markSaved)도 열린 체인을 닫는다.
    expect(doc.markSaved(doc.revision.revision)).toBe(true);
    expect((await set('ABCD', { ...history, breakChain: false })).ok).toBe(true);
    expect(doc.historyState().undoDepth).toBe(3);

    // 라벨·targetRef가 엔진 히스토리 단계에 남는다.
    const steps = doc.historySteps();
    expect(steps.length).toBe(4);
    expect(steps[2]?.label).toBe('셀 값 변경');
    expect(steps[2]?.targetRef).toBe(`xlsx:${sheet}!H1`);
  });
});
