import { describe, expect, it } from 'vitest';

import { COMMAND_SPECS, findCommand, runCommand } from '../src/browser/command.js';
import type { CommandContext, CommandOutcome } from '../src/browser/command.js';
import { createDemoWorkbook } from '../src/demo.js';

function newContext(): CommandContext {
  return {
    workbook: createDemoWorkbook(),
    fileName: 'demo.xlsx',
    currentSheet: '매출 요약',
    now: () => 1_766_000_000_000,
    nextId: () => 'cmd-test',
  };
}

/** 명령을 차례로 실행하며 워크북 상태를 이어 간다(실제 워크벤치와 같은 방식). */
function session(): {
  readonly context: CommandContext;
  run: (name: string, args?: Record<string, string>) => Promise<CommandOutcome>;
  sheet: (name: string) => NonNullable<CommandContext['workbook']['sheets'][number]> | undefined;
} {
  const context = newContext();
  return {
    get context() {
      return context;
    },
    async run(name, args = {}) {
      const outcome = await runCommand(name, args, context);
      if (outcome.workbook !== undefined) {
        (context as { workbook: CommandContext['workbook'] }).workbook = outcome.workbook;
      }
      return outcome;
    },
    sheet(name) {
      return context.workbook.sheets.find((candidate) => candidate.name === name);
    },
  };
}

async function run(name: string, args: Record<string, string> = {}): Promise<CommandOutcome> {
  return runCommand(name, args, newContext());
}

describe('명령 사양 (B207)', () => {
  it('모든 명령이 형식·지원 상태·설명을 갖는다', () => {
    for (const spec of COMMAND_SPECS) {
      expect(spec.name).not.toBe('');
      expect(spec.label).not.toBe('');
      expect(spec.description).not.toBe('');
      expect(['supported', 'partial', 'unsupported', undefined]).toContain(spec.status);
      expect(spec.formats ?? ['xlsx']).toContain('xlsx');
    }
  });

  it('미지원 명령은 실행하면 명확한 오류를 낸다', async () => {
    const chart = findCommand('edit-chart');
    expect(chart?.status).toBe('unsupported');
    expect(chart?.run).toBeUndefined();
    const outcome = await run('edit-chart');
    expect(outcome.result.status).toBe('error');
    expect(outcome.result.error?.code).toBe('unsupported');
    expect(outcome.result.error?.message).toContain('지원하지 않습니다');
  });

  it('수식 계약을 명시한다 — 재계산 미지원·허위 결과 없음', async () => {
    const outcome = await run('formula-contract');
    expect(outcome.result.status).toBe('ok');
    const data = outcome.result.data as {
      calculator: string;
      supportedFunctions: string[];
      policy: { onUnsupported: string; fabricateResult: boolean };
    };
    expect(data.calculator).toBe('subset');
    expect(data.supportedFunctions).toContain('SUM');
    expect(data.policy.onUnsupported).toBe('preserve-cached-value');
    expect(data.policy.fabricateResult).toBe(false);
  });
});

describe('범위·서식·병합 명령 (B201·B203·B204)', () => {
  it('read-range가 값 행렬과 통계를 돌려준다', async () => {
    const outcome = await run('read-range', { sheet: '매출 요약', range: 'A2:C3' });
    expect(outcome.result.status).toBe('ok');
    const data = outcome.result.data as { address: string; values: string[][]; stats: { cells: number } };
    expect(data.address).toBe('A2:C3');
    expect(data.stats.cells).toBe(6);
    expect(data.values[0]?.[0]).toBeTruthy();
  });

  it('write-range가 범위에 값을 쓴다', async () => {
    const s = session();
    const outcome = await s.run('write-range', { sheet: '매출 요약', range: 'B2:C2', values: '9\t8' });
    expect(outcome.result.status).toBe('ok');
    expect(s.sheet('매출 요약')?.rows[1]?.[1]?.value).toBe(9);
    expect(s.sheet('매출 요약')?.rows[1]?.[2]?.value).toBe(8);
  });

  it('style-range가 서식을 적용하고 clear-range가 keepStyle을 지킨다', async () => {
    const s = session();
    const styled = await s.run('style-range', {
      sheet: '매출 요약',
      range: 'A2:C2',
      bold: 'true',
      fill: '#FFD966',
      numFmt: '#,##0',
      align: 'center',
    });
    expect(styled.result.status).toBe('ok');
    expect(s.sheet('매출 요약')?.rows[1]?.[0]?.style).toMatchObject({
      bold: true,
      fill: '#FFD966',
      numFmt: '#,##0',
      align: 'center',
    });

    const cleared = await s.run('clear-range', { sheet: '매출 요약', range: 'A2:C2', keepStyle: 'true' });
    expect(cleared.result.status).toBe('ok');
    expect(s.sheet('매출 요약')?.rows[1]?.[0]?.value).toBeNull();
    expect(s.sheet('매출 요약')?.rows[1]?.[0]?.style).toMatchObject({ bold: true });

    const bad = await s.run('style-range', { sheet: '매출 요약', range: 'A1', fill: '보라색' });
    expect(bad.result.status).toBe('error');
    expect(bad.result.error?.code).toBe('bad-color');
  });

  it('merge-cells·unmerge-cells가 병합 목록을 갱신한다', async () => {
    const s = session();
    const merged = await s.run('merge-cells', { sheet: '매출 요약', range: 'A10:B10' });
    expect(merged.result.status).toBe('ok');
    expect(s.sheet('매출 요약')?.merges).toContain('A10:B10');

    const overlap = await s.run('merge-cells', { sheet: '표지', range: 'A1:B1' });
    expect(overlap.result.status).toBe('error');
    expect(overlap.result.error?.code).toBe('overlap');

    const unmerged = await s.run('unmerge-cells', { sheet: '표지', range: 'A1' });
    expect(unmerged.result.status).toBe('ok');
    expect(s.sheet('표지')?.merges).toBeUndefined();
  });
});

describe('시트 구조 명령 (B202)', () => {
  it('add/duplicate/rename/delete가 구조 서술자를 돌려준다', async () => {
    const s = session();
    const added = await s.run('add-sheet', { name: '구조' });
    expect(added.result.status).toBe('ok');
    expect(added.structure).toEqual({ kind: 'add', sheet: '구조' });
    expect(s.context.workbook.sheets.at(-1)?.name).toBe('구조');

    const duplicated = await s.run('duplicate-sheet', { sheet: '매출 요약', name: '매출 복사' });
    expect(duplicated.structure).toEqual({ kind: 'duplicate', source: '매출 요약', sheet: '매출 복사' });
    expect(s.context.workbook.sheets.at(-1)?.rows.length).toBe(s.sheet('매출 요약')?.rows.length);

    const renamed = await s.run('rename-sheet', { sheet: '일정', name: '노트' });
    expect(renamed.structure).toEqual({ kind: 'rename', from: '일정', to: '노트' });
    expect(s.sheet('노트')).toBeDefined();

    const deleted = await s.run('delete-sheet', { sheet: '체크리스트' });
    expect(deleted.structure).toEqual({ kind: 'delete', sheet: '체크리스트' });
    expect(s.sheet('체크리스트')).toBeUndefined();
  });

  it('마지막 시트 삭제·잘못된 이름을 거부한다', async () => {
    const single: CommandContext = {
      workbook: { meta: {}, sheets: [{ name: '하나', rows: [[{ value: null }]] }] },
      fileName: 'one.xlsx',
      currentSheet: '하나',
    };
    const last = await runCommand('delete-sheet', {}, single);
    expect(last.result.status).toBe('error');

    const invalid = await runCommand('rename-sheet', { name: 'a/b' }, single);
    expect(invalid.result.status).toBe('error');
    expect(invalid.result.error?.code).toBe('bad-name');
  });
});
