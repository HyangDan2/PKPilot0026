/**
 * WO-UI-0001 REV.00 — Phase 1 (P0 Data Loss Prevention) 단위 검증.
 *
 * 검증하는 것:
 *  1. 공통 Document Guard 판단 — 네 경로(새 문서·열기·드롭·닫기)가 같은 규칙을 쓴다.
 *  2. 저장 / 버리기 / 취소 3-way 해석과, 저장 실패·취소에서 문서가 유지되는 계약.
 *  3. **XLSX 저장 결과 무시 금지** — 실패·취소에는 Dirty가 풀리지 않는다(요구사항 4).
 *  4. SaveGate의 중복 실행 차단(비동기 저장 동시성, 요구사항 6).
 *  5. 플랫폼별 저장 성공 판정 차이(웹 다운로드 vs File System Access vs 데스크톱, 요구사항 7).
 */
import { describe, expect, it, vi } from 'vitest';

import { createDemoWorkbook } from '@pkpilot0026/xlsx/demo';
import { runCommand } from '@pkpilot0026/xlsx';

import {
  GUARD_ACTION_LABEL,
  GUARD_BLOCK_MESSAGE,
  SaveGate,
  classifySaveOutcome,
  evaluateGuard,
  pendingInputNeedsFlush,
  resolveGuardChoice,
  shouldClearDirty,
} from '../../apps/workbench/src/lib/document-guard';
import type { GuardActionKind, GuardState, SaveAttempt } from '../../apps/workbench/src/lib/document-guard';
import {
  OFFICE_MIME,
  createDesktopFileAccess,
  createWebFileAccess,
} from '../../apps/workbench/src/lib/platform/file-access';
import type { DesktopBridge, SaveRequest } from '../../apps/workbench/src/lib/platform/file-access';

const ACTIONS: readonly GuardActionKind[] = ['new', 'open', 'drop', 'close'];

const CLEAN: GuardState = { dirty: false, saving: false, transactionActive: false };

describe('Document Guard — 판단', () => {
  it('미저장 변경이 없으면 네 경로 모두 그대로 진행한다', () => {
    for (const action of ACTIONS) {
      expect(evaluateGuard(CLEAN, action)).toEqual({ kind: 'proceed' });
    }
  });

  it('Dirty면 네 경로 모두 3-way 확인을 요구한다', () => {
    for (const action of ACTIONS) {
      expect(evaluateGuard({ ...CLEAN, dirty: true }, action)).toEqual({ kind: 'confirm', reason: 'dirty' });
    }
  });

  it('저장 중에는 어떤 이탈 요청도 받지 않는다(중복 실행 차단)', () => {
    for (const action of ACTIONS) {
      expect(evaluateGuard({ ...CLEAN, saving: true, dirty: true }, action)).toEqual({
        kind: 'blocked',
        reason: 'saving',
      });
    }
  });

  it('활성 Transaction 중에는 저장·이탈 모두 막는다(미커밋 편집 유실 방지)', () => {
    for (const action of ACTIONS) {
      expect(evaluateGuard({ ...CLEAN, transactionActive: true, dirty: true }, action)).toEqual({
        kind: 'blocked',
        reason: 'transaction',
      });
    }
  });

  it('차단 사유가 우선순위를 가진다 — 저장 중 > Transaction > Dirty', () => {
    expect(evaluateGuard({ dirty: true, saving: true, transactionActive: true }, 'new')).toEqual({
      kind: 'blocked',
      reason: 'saving',
    });
    expect(evaluateGuard({ dirty: true, saving: false, transactionActive: true }, 'new')).toEqual({
      kind: 'blocked',
      reason: 'transaction',
    });
  });

  it('네 경로의 사람이 읽는 라벨과 차단 문구가 있다', () => {
    for (const action of ACTIONS) expect(GUARD_ACTION_LABEL[action].length).toBeGreaterThan(1);
    expect(GUARD_BLOCK_MESSAGE.saving).toContain('저장');
    expect(GUARD_BLOCK_MESSAGE.transaction).toContain('트랜잭션');
  });
});

describe('3-way 선택 — 저장 / 버리기 / 취소', () => {
  const saved: SaveAttempt = { ok: true, confirmation: 'download', fileName: 'a.xlsx' };
  const canceled: SaveAttempt = { ok: false, reason: 'canceled', message: '저장을 취소했습니다 — 변경사항은 그대로 남아 있습니다.' };
  const failed: SaveAttempt = { ok: false, reason: 'failed', message: '저장에 실패했습니다' };

  it('취소는 문서를 그대로 두고 다이얼로그를 닫는다', () => {
    expect(resolveGuardChoice('cancel', null)).toBe('stay');
    expect(resolveGuardChoice('cancel', canceled)).toBe('stay');
  });

  it('버리기는 저장 없이 보류 동작을 실행한다', () => {
    expect(resolveGuardChoice('discard', null)).toBe('proceed');
  });

  it('저장이 확인돼야만 보류 동작을 실행한다', () => {
    expect(resolveGuardChoice('save', saved)).toBe('proceed');
    expect(resolveGuardChoice('save', canceled)).toBe('retry');
    expect(resolveGuardChoice('save', failed)).toBe('retry');
    expect(resolveGuardChoice('save', null)).toBe('retry');
  });

  it('저장 취소·실패 문구는 변경사항이 남아 있음을 밝힌다', () => {
    expect(canceled.ok).toBe(false);
    if (!canceled.ok) expect(canceled.message).toContain('그대로');
    if (!canceled.ok) expect(canceled.reason).toBe('canceled');
  });
});

describe('저장 결과 판정 — 플랫폼 차이(§7)', () => {
  it('null(어댑터 예외)은 실패로 본다', () => {
    const attempt = classifySaveOutcome(null);
    expect(attempt.ok).toBe(false);
    if (!attempt.ok) expect(attempt.reason).toBe('failed');
  });

  it('취소와 실패를 구분한다', () => {
    const canceled = classifySaveOutcome({
      saved: false,
      reason: 'canceled',
      fileName: 'a.xlsx',
      byteLength: 3,
      digest: 'd',
    });
    expect(canceled.ok).toBe(false);
    if (!canceled.ok) {
      expect(canceled.reason).toBe('canceled');
      expect(canceled.message).toContain('취소');
    }

    const failed = classifySaveOutcome({
      saved: false,
      reason: 'failed',
      error: '디스크가 가득 찼습니다',
      fileName: 'a.xlsx',
      byteLength: 3,
      digest: 'd',
    });
    expect(failed.ok).toBe(false);
    if (!failed.ok) expect(failed.message).toContain('디스크가 가득');
  });

  it('confirmation이 없으면 다운로드 판정으로 기록한다(하위 호환)', () => {
    const attempt = classifySaveOutcome({ saved: true, fileName: 'a.xlsx', byteLength: 3, digest: 'd' });
    expect(attempt).toEqual({ ok: true, confirmation: 'download', fileName: 'a.xlsx' });
  });
});

describe('요구사항 4 — XLSX 저장 결과를 확인한 뒤에만 Dirty 해제', () => {
  const okAttempt: SaveAttempt = { ok: true, confirmation: 'download', fileName: 'a.xlsx' };
  const failedAttempt: SaveAttempt = { ok: false, reason: 'failed', message: '저장 실패' };
  const canceledAttempt: SaveAttempt = { ok: false, reason: 'canceled', message: '저장 취소' };

  it('명령 성공 + 저장 확인일 때만 Dirty를 푼다', () => {
    expect(shouldClearDirty('ok', okAttempt)).toBe(true);
  });

  it('저장 실패·취소·미시도에서는 Dirty를 풀지 않는다', () => {
    expect(shouldClearDirty('ok', failedAttempt)).toBe(false);
    expect(shouldClearDirty('ok', canceledAttempt)).toBe(false);
    expect(shouldClearDirty('ok', null)).toBe(false);
  });

  it('명령 자체가 실패하면 저장이 확인돼도 Dirty를 풀지 않는다', () => {
    expect(shouldClearDirty('error', okAttempt)).toBe(false);
  });

  it('실제 XLSX 엔진 내보내기 + 실패 어댑터 조합에서도 Dirty가 유지된다', async () => {
    const workbook = createDemoWorkbook();
    const outcome = await runCommand('export-xlsx', {}, { workbook, fileName: 'demo.xlsx', currentSheet: '' });
    expect(outcome.result.status).toBe('ok');
    const artifact = outcome.artifacts[0];
    expect(artifact).toBeDefined();

    // 저장이 취소된 어댑터(File System Access 대화상자를 닫은 경우)
    const canceledAdapter = createWebFileAccess({
      download: () => undefined,
      savePicker: async () => null,
    });
    const canceledOutcome = await canceledAdapter.save({
      bytes: artifact!.bytes,
      fileName: artifact!.fileName,
      mediaType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    expect(shouldClearDirty(outcome.result.status, classifySaveOutcome(canceledOutcome))).toBe(false);

    // 쓰기가 실패한 어댑터
    const failedAdapter = createWebFileAccess({
      download: () => undefined,
      savePicker: async () => {
        throw new Error('QuotaExceededError');
      },
    });
    const failedOutcome = await failedAdapter.save({
      bytes: artifact!.bytes,
      fileName: artifact!.fileName,
      mediaType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    expect(shouldClearDirty(outcome.result.status, classifySaveOutcome(failedOutcome))).toBe(false);

    // 다운로드로 넘긴 어댑터 — 이때만 Dirty를 푼다
    const okAdapter = createWebFileAccess({ download: () => undefined });
    const okOutcome = await okAdapter.save({
      bytes: artifact!.bytes,
      fileName: artifact!.fileName,
      mediaType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    expect(shouldClearDirty(outcome.result.status, classifySaveOutcome(okOutcome))).toBe(true);
  });
});

describe('요구사항 6 — 비동기 저장 중복 실행 차단(SaveGate)', () => {
  it('진행 중인 저장이 있으면 같은 약속을 돌려주고 작업을 다시 시작하지 않는다', async () => {
    const gate = new SaveGate();
    let resolveTask: ((value: SaveAttempt) => void) | null = null;
    const task = vi.fn(
      () =>
        new Promise<SaveAttempt>((resolve) => {
          resolveTask = resolve;
        }),
    );

    const first = gate.run(task);
    expect(gate.busy).toBe(true);
    const second = gate.run(task);
    const third = gate.run(task);

    expect(task).toHaveBeenCalledTimes(1);
    expect(gate.runs).toBe(1);
    expect(second).toBe(first);
    expect(third).toBe(first);

    resolveTask!({ ok: true, confirmation: 'download', fileName: 'a.xlsx' });
    const result = await first;
    expect(result.ok).toBe(true);
    await expect(second).resolves.toEqual(result);
    expect(gate.busy).toBe(false);
  });

  it('저장이 끝나면 다시 실행할 수 있다(재시도 경로)', async () => {
    const gate = new SaveGate();
    const task = vi.fn(async (): Promise<SaveAttempt> => ({ ok: false, reason: 'failed', message: '실패' }));
    await gate.run(task);
    await gate.run(task);
    expect(gate.runs).toBe(2);
    expect(task).toHaveBeenCalledTimes(2);
  });

  it('작업이 던진 예외도 실패 판정으로 바꾸고 Dirty를 건드리지 않는다', async () => {
    const gate = new SaveGate();
    const attempt = await gate.run(async () => {
      throw new Error('어댑터 예외');
    });
    expect(attempt.ok).toBe(false);
    if (!attempt.ok) {
      expect(attempt.reason).toBe('failed');
      expect(attempt.message).toContain('어댑터 예외');
    }
    expect(gate.busy).toBe(false);
  });
});

describe('요구사항 6 — 미적용 입력', () => {
  it('입력줄에 아직 반영하지 않은 텍스트가 있으면 저장 전에 반영해야 한다', () => {
    expect(pendingInputNeedsFlush('새 값', '옛 값')).toBe(true);
    expect(pendingInputNeedsFlush(null, '옛 값')).toBe(false);
    expect(pendingInputNeedsFlush('같은 값', '같은 값')).toBe(false);
    expect(pendingInputNeedsFlush('', '')).toBe(false);
  });
});

describe('저장 어댑터 — 웹(다운로드 vs File System Access)', () => {
  const request: SaveRequest = {
    bytes: new Uint8Array([1, 2, 3]),
    fileName: 'a.xlsx',
    mediaType: OFFICE_MIME.xlsx,
  };

  it('다운로드 폴백: 바이트를 넘기고 `download`로 기록한다(취소·실패 판정 없음)', async () => {
    const download = vi.fn();
    const adapter = createWebFileAccess({ download });
    const outcome = await adapter.save(request);
    expect(download).toHaveBeenCalledTimes(1);
    expect(outcome.saved).toBe(true);
    expect(outcome.confirmation).toBe('download');
  });

  it('File System Access: 쓰기가 끝나야만 `written`이다', async () => {
    const download = vi.fn();
    const adapter = createWebFileAccess({
      download,
      savePicker: async () => ({ fileName: '선택한이름.xlsx' }),
    });
    const outcome = await adapter.save(request);
    expect(download).not.toHaveBeenCalled();
    expect(outcome.saved).toBe(true);
    expect(outcome.confirmation).toBe('written');
    expect(outcome.fileName).toBe('선택한이름.xlsx');
  });

  it('File System Access: 대화상자를 닫으면 null → 취소', async () => {
    const adapter = createWebFileAccess({ download: () => undefined, savePicker: async () => null });
    const outcome = await adapter.save(request);
    expect(outcome.saved).toBe(false);
    expect(outcome.reason).toBe('canceled');
  });

  it('File System Access: AbortError도 취소로 판정한다', async () => {
    const adapter = createWebFileAccess({
      download: () => undefined,
      savePicker: async () => {
        const error = new Error('사용자가 취소했습니다');
        error.name = 'AbortError';
        throw error;
      },
    });
    const outcome = await adapter.save(request);
    expect(outcome.saved).toBe(false);
    expect(outcome.reason).toBe('canceled');
  });

  it('File System Access: 쓰기 실패는 failed + 메시지로 구분한다', async () => {
    const adapter = createWebFileAccess({
      download: () => undefined,
      savePicker: async () => {
        throw new Error('디스크 오류');
      },
    });
    const outcome = await adapter.save(request);
    expect(outcome.saved).toBe(false);
    expect(outcome.reason).toBe('failed');
    expect(outcome.error).toContain('디스크 오류');
  });
});

describe('저장 어댑터 — 데스크톱(Tauri)', () => {
  const bytes = new Uint8Array([9, 9, 9]);

  function bridge(overrides: Partial<DesktopBridge>): DesktopBridge {
    return {
      openDialog: async () => null,
      saveDialog: async () => null,
      readFile: async () => bytes,
      writeFile: async () => undefined,
      basename: (path) => path.split('/').pop() ?? path,
      onDropPaths: () => () => undefined,
      ...overrides,
    };
  }

  const request: SaveRequest = { bytes, fileName: 'deck.pptx', mediaType: OFFICE_MIME.pptx };

  it('대화상자를 닫으면 취소(파일 쓰기 없음)', async () => {
    const writeFile = vi.fn(async () => undefined);
    const adapter = createDesktopFileAccess(bridge({ writeFile }));
    const outcome = await adapter.save(request);
    expect(outcome.saved).toBe(false);
    expect(outcome.reason).toBe('canceled');
    expect(writeFile).not.toHaveBeenCalled();
  });

  it('쓰기가 끝나야만 저장 성공(`written`)이다', async () => {
    const adapter = createDesktopFileAccess(bridge({ saveDialog: async () => '/tmp/out/deck.pptx' }));
    const outcome = await adapter.save(request);
    expect(outcome.saved).toBe(true);
    expect(outcome.confirmation).toBe('written');
    expect(outcome.path).toBe('/tmp/out/deck.pptx');
  });

  it('쓰기 실패는 취소가 아니라 실패로 보고한다', async () => {
    const adapter = createDesktopFileAccess(
      bridge({
        saveDialog: async () => '/tmp/out/deck.pptx',
        writeFile: async () => {
          throw new Error('EACCES');
        },
      }),
    );
    const outcome = await adapter.save(request);
    expect(outcome.saved).toBe(false);
    expect(outcome.reason).toBe('failed');
    expect(outcome.error).toContain('EACCES');
  });
});
