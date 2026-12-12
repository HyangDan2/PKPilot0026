/**
 * WO-UI-0001 REV.00 Phase 1 (P0) — 교정 2차 회귀 검증 (MUSE-QA-FAIL-20261212-001).
 *
 * 검증하는 것:
 *  1. **§4** — XLSX 수식 입력줄 flush가 실패하면 내보내기·저장을 시작하지 않는다.
 *     Dirty는 풀리지 않고(markSaved 미호출), 입력줄도 지워지지 않으며, 비소멸 배너와 상태바에
 *     같은 사유가 남는다. Guard의 "저장 후 계속"은 실패로 판정돼 다이얼로그가 유지된다.
 *  2. **§6** — 부가 산출물(`extra`)까지 쓰기가 확인된 뒤에만 Dirty를 푼다.
 *  3. 정상 경로·취소·명령 실패·예외에서 기존 계약이 그대로라는 것.
 */
import { describe, expect, it } from 'vitest';

import type { CommandResult } from '@pkpilot0026/xlsx';
import { createDemoWorkbook } from '@pkpilot0026/xlsx/demo';

import { resolveGuardChoice } from '../../apps/workbench/src/lib/document-guard';
import type { SaveAttempt } from '../../apps/workbench/src/lib/document-guard';
import {
  FLUSH_FAILED_MESSAGE,
  companionSaveFailedMessage,
  flushPendingInput,
  pickMainArtifact,
  saveXlsxDocument,
} from '../../apps/workbench/src/lib/xlsx-save';
import type {
  XlsxExportArtifact,
  XlsxExportOutcome,
  XlsxSaveHooks,
} from '../../apps/workbench/src/lib/xlsx-save';

const OK_ATTEMPT: SaveAttempt = { ok: true, confirmation: 'download', fileName: 'a.xlsx' };

function commandResult(overrides: Partial<CommandResult> = {}): CommandResult {
  return {
    id: 'cmd-1',
    command: 'export-xlsx',
    label: 'XLSX 내보내기',
    status: 'ok',
    startedAt: '2026-12-12T00:00:00.000Z',
    finishedAt: '2026-12-12T00:00:00.010Z',
    durationMs: 10,
    summary: '내보내기 완료',
    data: {},
    warnings: [],
    ...overrides,
  };
}

function artifact(fileName = 'browser-workbook.xlsx'): XlsxExportArtifact {
  return { fileName, bytes: new Uint8Array([1, 2, 3]), mediaType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
}

/** 파이프라인이 화면 상태를 건드린 순서를 그대로 기록한다(순서 계약 검증용). */
interface Harness {
  readonly hooks: XlsxSaveHooks;
  readonly events: string[];
  readonly alerts: string[];
  readonly errors: string[];
  readonly oks: string[];
  readonly persisted: string[];
  readonly exportedWorkbooks: unknown[];
  marked: number;
  busy: boolean[];
}

function harness(
  outcome: XlsxExportOutcome,
  options: {
    persist?: (fileName: string) => SaveAttempt;
    applyCellInput?: XlsxSaveHooks['applyCellInput'];
    exportThrows?: Error;
  } = {},
): Harness {
  const events: string[] = [];
  const alerts: string[] = [];
  const errors: string[] = [];
  const oks: string[] = [];
  const persisted: string[] = [];
  const exportedWorkbooks: unknown[] = [];
  const state: Harness = {
    events,
    alerts,
    errors,
    oks,
    persisted,
    exportedWorkbooks,
    marked: 0,
    busy: [],
    hooks: {
      recordFlushEdit: (label) => {
        events.push(`flush:${label}`);
      },
      applyFlushedWorkbook: () => {
        events.push('apply');
      },
      exportWorkbook: async (target) => {
        events.push('export');
        exportedWorkbooks.push(target);
        if (options.exportThrows !== undefined) throw options.exportThrows;
        return outcome;
      },
      persist: async (_bytes, fileName) => {
        events.push(`persist:${fileName}`);
        persisted.push(fileName);
        return options.persist === undefined ? OK_ATTEMPT : options.persist(fileName);
      },
      raiseAlert: (message) => {
        events.push('alert');
        alerts.push(message);
      },
      showError: (message) => {
        events.push('error');
        errors.push(message);
      },
      showOk: (message) => {
        events.push('ok');
        oks.push(message);
      },
      submitHistory: () => {
        events.push('history');
      },
      markSaved: () => {
        events.push('markSaved');
        state.marked += 1;
      },
      setBusy: (busy) => {
        state.busy.push(busy);
      },
      ...(options.applyCellInput === undefined ? {} : { applyCellInput: options.applyCellInput }),
    },
  };
  return state;
}

const WORKBOOK = createDemoWorkbook();

describe('§4 — XLSX 수식 입력줄 flush 실패는 저장을 중단한다', () => {
  it('flush가 던지면 내보내기·저장을 시작하지 않고 Dirty·입력을 유지한 채 실패를 보고한다', async () => {
    const h = harness(
      { result: commandResult(), artifacts: [artifact()] },
      {
        applyCellInput: () => {
          throw new Error('시트가 없습니다: Sheet1');
        },
      },
    );

    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'B7', pendingText: '미반영 입력', currentCellText: '' },
      h.hooks,
    );

    // ① 저장 중단 — 엔진 내보내기도 파일 쓰기도 일어나지 않는다.
    expect(attempt.ok).toBe(false);
    expect(h.events).not.toContain('export');
    expect(h.persisted).toEqual([]);
    expect(attempt.ok === false && attempt.reason).toBe('failed');

    // ② Dirty 유지 — markSaved(=setDirty(false))가 호출되지 않았고, 모델도 반영되지 않았다.
    expect(h.marked).toBe(0);
    expect(h.events).not.toContain('markSaved');
    expect(h.events).not.toContain('apply');

    // ③ 비소멸 배너 + 상태바 — 같은 사유가 두 채널에 남는다.
    expect(h.alerts).toHaveLength(1);
    expect(h.errors).toEqual(h.alerts);
    expect(h.alerts[0]).toContain(FLUSH_FAILED_MESSAGE);
    expect(h.alerts[0]).toContain('시트가 없습니다');
    expect(attempt.ok === false && attempt.message).toBe(h.alerts[0]);

    // ④ 저장 진행 표시도 켜지 않았다(내보내기 전에 멈췄으므로).
    expect(h.busy).toEqual([]);
  });

  it('같은 실패에서 Guard의 "저장 후 계속"은 retry로 판정돼 다이얼로그가 유지된다', async () => {
    const h = harness(
      { result: commandResult(), artifacts: [artifact()] },
      {
        applyCellInput: () => {
          throw new Error('반영 실패');
        },
      },
    );
    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'B7', pendingText: '보류', currentCellText: '' },
      h.hooks,
    );
    expect(resolveGuardChoice('save', attempt)).toBe('retry');
    expect(h.alerts).toHaveLength(1);
  });

  it('flush에 성공하면 반영된 워크북을 내보내고, 그때만 Dirty를 푼다(순서 고정)', async () => {
    const h = harness({ result: commandResult(), artifacts: [artifact()] });
    const flushedWorkbook = { ...WORKBOOK, sheets: WORKBOOK.sheets.map((sheet) => ({ ...sheet })) };
    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'B7', pendingText: '반영될 값', currentCellText: '' },
      {
        ...h.hooks,
        applyCellInput: () => ({
          workbook: flushedWorkbook,
          cell: { value: { kind: 'string', value: '반영될 값' } },
        }) as ReturnType<NonNullable<XlsxSaveHooks['applyCellInput']>>,
      },
    );

    expect(attempt.ok).toBe(true);
    expect(h.events).toEqual([
      'flush:Sheet1!B7 값 변경(저장 전 반영)',
      'apply',
      'export',
      'history',
      `persist:${artifact().fileName}`,
      'markSaved',
      'ok',
    ]);
    // flush 결과가 그대로 내보내기 대상이 된다(반영 전 워크북으로 저장하지 않는다).
    expect(h.exportedWorkbooks[0]).toBe(flushedWorkbook);
  });

  it('미적용 입력이 없으면 flush를 시도하지 않는다', async () => {
    const h = harness({ result: commandResult(), artifacts: [artifact()] });
    let called = 0;
    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'B7', pendingText: '같은 값', currentCellText: '같은 값' },
      {
        ...h.hooks,
        applyCellInput: () => {
          called += 1;
          throw new Error('호출되면 안 된다');
        },
      },
    );
    expect(called).toBe(0);
    expect(attempt.ok).toBe(true);
    expect(h.marked).toBe(1);
  });

  it('flushPendingInput은 예외를 실패 결과로 옮기고, 성공 값은 그대로 돌려준다', () => {
    expect(flushPendingInput(() => 7)).toEqual({ ok: true, value: 7 });
    const failed = flushPendingInput(() => {
      throw new Error('boom');
    });
    expect(failed.ok).toBe(false);
    expect(failed.ok === false && failed.message).toContain(FLUSH_FAILED_MESSAGE);
    expect(failed.ok === false && failed.message).toContain('boom');
  });
});

describe('§6 — 부가 산출물까지 확인한 뒤에만 Dirty를 푼다', () => {
  it('부가 산출물 쓰기가 실패하면 본문이 저장됐어도 Dirty를 유지하고 재저장을 요구한다', async () => {
    const main = artifact('browser-workbook.xlsx');
    const companion = artifact('browser-workbook.report.csv');
    const h = harness(
      { result: commandResult(), artifacts: [main, companion] },
      {
        persist: (fileName) => (fileName === companion.fileName ? { ok: false, reason: 'failed', message: '부가 저장 실패' } : OK_ATTEMPT),
      },
    );

    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'A1', pendingText: null, currentCellText: '' },
      h.hooks,
    );

    // 본문은 저장됐고, 부가 산출물은 실패했다 — 그 사실이 순서대로 남는다.
    expect(h.persisted).toEqual([main.fileName, companion.fileName]);
    expect(h.marked).toBe(0);
    expect(h.events).not.toContain('markSaved');
    expect(attempt.ok).toBe(false);
    expect(h.alerts).toHaveLength(1);
    expect(h.alerts[0]).toBe(companionSaveFailedMessage(main.fileName, [companion.fileName]));
    expect(h.alerts[0]).toContain(companion.fileName);
    expect(h.alerts[0]).toContain('변경 표시는 유지');
  });

  it('부가 산출물까지 성공하면 그때 Dirty를 푼다', async () => {
    const main = artifact('browser-workbook.xlsx');
    const companion = artifact('browser-workbook.report.csv');
    const h = harness({ result: commandResult(), artifacts: [main, companion] });

    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'A1', pendingText: null, currentCellText: '' },
      h.hooks,
    );

    expect(attempt.ok).toBe(true);
    expect(h.persisted).toEqual([main.fileName, companion.fileName]);
    expect(h.marked).toBe(1);
    expect(h.events.indexOf('markSaved')).toBeGreaterThan(h.events.indexOf(`persist:${companion.fileName}`));
  });

  it('본문 산출물은 .xlsx를 우선하고, 없으면 첫 산출물을 쓴다', () => {
    const report = artifact('report.csv');
    const book = artifact('book.XLSX');
    expect(pickMainArtifact({ result: commandResult(), artifacts: [report, book] })?.fileName).toBe('book.XLSX');
    expect(pickMainArtifact({ result: commandResult(), artifacts: [report] })?.fileName).toBe('report.csv');
    expect(pickMainArtifact({ result: commandResult(), artifacts: [] })).toBeUndefined();
  });
});

describe('기존 저장 계약 회귀 — 취소·명령 실패·예외', () => {
  it('사용자 취소로 파일을 쓰지 못하면 Dirty를 풀지 않고 그대로 보고한다', async () => {
    const canceled: SaveAttempt = { ok: false, reason: 'canceled', message: '저장을 취소했습니다' };
    const h = harness({ result: commandResult(), artifacts: [artifact()] }, { persist: () => canceled });
    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'A1', pendingText: null, currentCellText: '' },
      h.hooks,
    );
    expect(attempt).toBe(canceled);
    expect(h.marked).toBe(0);
    // 어댑터가 이미 배너를 띄우므로 중복 배너를 만들지 않는다(상태바만).
    expect(h.alerts).toEqual([]);
    expect(h.errors).toEqual(['내보내기 완료']);
  });

  it('명령이 실패하면 파일을 쓰지 않고 배너·상태바에 사유를 남긴다', async () => {
    const h = harness({ result: commandResult({ status: 'error', summary: '시트를 찾지 못했습니다' }), artifacts: [artifact()] });
    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'A1', pendingText: null, currentCellText: '' },
      h.hooks,
    );
    expect(attempt.ok).toBe(false);
    expect(h.persisted).toEqual([]);
    expect(h.alerts[0]).toContain('시트를 찾지 못했습니다');
    expect(h.marked).toBe(0);
  });

  it('산출물이 비어 있으면 저장 실패로 보고하고 Dirty를 유지한다', async () => {
    const h = harness({ result: commandResult(), artifacts: [] });
    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'A1', pendingText: null, currentCellText: '' },
      h.hooks,
    );
    expect(attempt.ok).toBe(false);
    expect(h.alerts).toHaveLength(1);
    expect(h.marked).toBe(0);
  });

  it('내보내기 예외는 저장 실패로 옮겨지고 진행 표시가 꺼진다', async () => {
    const h = harness({ result: commandResult(), artifacts: [artifact()] }, { exportThrows: new Error('워커 붕괴') });
    const attempt = await saveXlsxDocument(
      { workbook: WORKBOOK, sheetName: 'Sheet1', reference: 'A1', pendingText: null, currentCellText: '' },
      h.hooks,
    );
    expect(attempt.ok).toBe(false);
    expect(h.alerts[0]).toContain('워커 붕괴');
    expect(h.busy).toEqual([true, false]);
    expect(h.marked).toBe(0);
  });
});
