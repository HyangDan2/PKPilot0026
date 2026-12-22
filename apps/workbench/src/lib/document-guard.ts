/**
 * 공통 Document Guard — WO-UI-0001 REV.00 Phase 1 (P0 Data Loss Prevention, C01·C02).
 *
 * 신규 문서 만들기 · 파일 열기 · 파일 드롭 · 창 닫기 네 경로가 **같은 판단**을 쓰도록
 * 결정 로직을 React·DOM에서 떼어 놓았다. 이 파일은 부수 효과가 없다(Vitest에서 그대로 검증).
 *
 * 규칙(WO §1–§6):
 *  1. 저장이 진행 중이면 어떤 이탈 요청도 받지 않는다(중복 실행·경합 차단). `blocked(saving)`
 *  2. 활성 Transaction이 있으면 저장·이탈 모두 막는다(미커밋 편집 유실 방지). `blocked(transaction)`
 *  3. 미저장 변경(Dirty)이 있으면 3-way 확인(저장 후 진행 / 버리고 진행 / 취소). `confirm`
 *  4. 아니면 그대로 진행. `proceed`
 *
 * 저장 결과 판정은 플랫폼마다 다르다(§7):
 *  - 데스크톱(Tauri)과 브라우저 File System Access API는 **파일 쓰기 완료**를 확인할 수 있어
 *    `confirmation: 'written'`이 된다. 사용자가 저장 대화상자를 닫으면 `canceled`다.
 *  - `<a download>` 폴백은 브라우저에 바이트를 넘길 뿐 저장 완료도 취소도 알 수 없다.
 *    그래서 `confirmation: 'download'`로 기록하고, 취소/실패 판정을 만들지 않는다.
 */
import type { SaveOutcome } from './platform/file-access';

/** Guard가 지키는 이탈 경로 — 다섯 가지가 같은 판단을 공유한다. */
export type GuardActionKind = 'new' | 'open' | 'drop' | 'close' | 'close-document';

export interface GuardState {
  /** 미저장 변경이 있는가(XLSX `dirty` · PPTX/DOCX `officeDirty`). */
  readonly dirty: boolean;
  /** 저장이 진행 중인가. */
  readonly saving: boolean;
  /** 엔진 Transaction이 열려 있는가(PPTX·DOCX). */
  readonly transactionActive: boolean;
}

export type GuardDecision =
  | { readonly kind: 'proceed' }
  | { readonly kind: 'confirm'; readonly reason: 'dirty' }
  | { readonly kind: 'blocked'; readonly reason: 'saving' | 'transaction' };

export function evaluateGuard(state: GuardState, _action: GuardActionKind): GuardDecision {
  if (state.saving) return { kind: 'blocked', reason: 'saving' };
  if (state.transactionActive) return { kind: 'blocked', reason: 'transaction' };
  if (state.dirty) return { kind: 'confirm', reason: 'dirty' };
  return { kind: 'proceed' };
}

/** 확인 다이얼로그 문구 — 경로마다 무엇을 하려는지 밝힌다. */
export const GUARD_ACTION_LABEL: Readonly<Record<GuardActionKind, string>> = {
  new: '새 문서 만들기',
  open: '다른 파일 열기',
  drop: '파일 열기',
  close: '앱 닫기',
  'close-document': '문서 닫기',
};

export const GUARD_BLOCK_MESSAGE: Readonly<Record<'saving' | 'transaction', string>> = {
  saving: '저장이 진행 중입니다 — 끝난 뒤에 다시 시도하세요.',
  transaction: '열린 트랜잭션이 있습니다 — 먼저 커밋하거나 취소해야 저장하거나 다른 문서로 이동할 수 있습니다.',
};

/* ── 저장 결과 ─────────────────────────────────────────────────────── */

export type SaveConfirmation = 'written' | 'download';

export type SaveAttempt =
  | { readonly ok: true; readonly confirmation: SaveConfirmation; readonly fileName: string }
  | {
      readonly ok: false;
      /** canceled = 사용자가 저장 대화상자를 닫음 · failed = 쓰기 실패 · blocked = Transaction 등 선행 조건 */
      readonly reason: 'canceled' | 'failed' | 'blocked';
      readonly message: string;
    };

/** 어댑터 결과(또는 어댑터가 던진 예외를 감싼 null)를 Guard가 쓰는 판정으로 옮긴다. */
export function classifySaveOutcome(outcome: SaveOutcome | null): SaveAttempt {
  if (outcome === null) {
    return {
      ok: false,
      reason: 'failed',
      message: '저장 경로를 얻지 못했습니다 — 파일을 쓰지 못했고 변경사항은 그대로 남아 있습니다.',
    };
  }
  if (!outcome.saved) {
    if (outcome.reason === 'failed') {
      return {
        ok: false,
        reason: 'failed',
        message: outcome.error ?? '저장에 실패했습니다 — 변경사항은 그대로 남아 있습니다.',
      };
    }
    return {
      ok: false,
      reason: 'canceled',
      message: '저장을 취소했습니다 — 변경사항은 그대로 남아 있습니다.',
    };
  }
  return {
    ok: true,
    confirmation: outcome.confirmation ?? 'download',
    fileName: outcome.fileName,
  };
}

/**
 * Dirty를 풀어도 되는가 — **요구사항 4**의 단일 판정 지점.
 *
 * XLSX 저장 경로는 예전에 저장 결과를 보지 않고 `setDirty(false)`를 불렀다. 이제 파일 쓰기가
 * 확인(`attempt.ok`)되고 명령 자체가 성공(`status === 'ok'`)했을 때만 Dirty를 푼다.
 */
export function shouldClearDirty(
  commandStatus: 'ok' | 'error' | undefined,
  attempt: SaveAttempt | null,
): boolean {
  return commandStatus === 'ok' && attempt !== null && attempt.ok;
}

/* ── 3-way 선택 ────────────────────────────────────────────────────── */

export type GuardChoice = 'save' | 'discard' | 'cancel';

/** proceed = 보류된 동작 실행 · stay = 문서 유지하고 다이얼로그 닫기 · retry = 실패, 다이얼로그 유지 */
export type GuardResolution = 'proceed' | 'stay' | 'retry';

export function resolveGuardChoice(choice: GuardChoice, save: SaveAttempt | null): GuardResolution {
  switch (choice) {
    case 'cancel':
      return 'stay';
    case 'discard':
      return 'proceed';
    case 'save':
      if (save === null) return 'retry';
      return save.ok ? 'proceed' : 'retry';
  }
}

/* ── 저장 게이트(단일 실행) ────────────────────────────────────────── */

/**
 * 비동기 저장의 **동시성/경합 방지** — 진행 중인 저장이 있으면 새 실행을 만들지 않고
 * 같은 약속을 돌려준다(요구사항 6). 저장이 실패해도 Dirty는 호출자(App)가 건드리지 않는다.
 */
export class SaveGate {
  #inFlight: Promise<SaveAttempt> | null = null;
  #runs = 0;

  get busy(): boolean {
    return this.#inFlight !== null;
  }

  /** 실제로 저장을 시작한 횟수 — 중복 요청이 실행되지 않았음을 테스트가 확인한다. */
  get runs(): number {
    return this.#runs;
  }

  run(task: () => Promise<SaveAttempt>): Promise<SaveAttempt> {
    const active = this.#inFlight;
    if (active !== null) return active;
    this.#runs += 1;
    const started = (async (): Promise<SaveAttempt> => {
      try {
        return await task();
      } catch (cause) {
        return {
          ok: false,
          reason: 'failed',
          message: `저장 중 예외: ${cause instanceof Error ? cause.message : String(cause)} — 변경사항은 그대로 남아 있습니다.`,
        };
      } finally {
        this.#inFlight = null;
      }
    })();
    this.#inFlight = started;
    return started;
  }
}

/* ── 미적용 입력 ───────────────────────────────────────────────────── */

/**
 * 저장 직전, 아직 모델에 반영되지 않은 편집(수식 입력줄의 텍스트)을 반영해야 하는가.
 *
 * 요구사항 6의 "미적용 입력 유실 방지" — 사용자가 셀에 값을 타이핑한 채 저장을 누르면
 * 지금까지는 그 입력이 저장에서 빠졌다.
 */
export function pendingInputNeedsFlush(editText: string | null, currentValue: string): boolean {
  return editText !== null && editText !== currentValue;
}
