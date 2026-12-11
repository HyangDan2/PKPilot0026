/**
 * XLSX 되돌리기 스택 — B312(워크벤치 몫).
 *
 * Pickle A의 Transaction/History는 PPTX·DOCX 엔진에 있다(A306). XLSX는 모델이 불변 객체라
 * 워크벤치가 **문서 상태 스냅샷**(모델 + 패키지 + 편집 플래그)을 쌓는 방식으로 같은
 * 계약 모양(`HistoryState`·`UndoRedoResult`)을 구현한다. 깊이 100은 A와 맞춘다.
 */
import type { HistoryState } from '@pkpilot0026/contracts';
import type { Workbook, WorkbookPackage } from '@pkpilot0026/xlsx';

export const HISTORY_DEPTH = 100;

export interface XlsxSnapshot {
  readonly workbook: Workbook;
  readonly pkg: WorkbookPackage | null;
  readonly dirty: boolean;
  readonly label: string;
}

export interface XlsxUndoRedoResult {
  readonly ok: boolean;
  readonly direction: 'undo' | 'redo';
  readonly revisionBefore: string;
  readonly revisionAfter: string;
  readonly changedParts: readonly string[];
  readonly history: HistoryState;
  readonly snapshot?: XlsxSnapshot;
  readonly error?: { readonly code: string; readonly message: string };
}

export class SnapshotHistory {
  readonly #undo: XlsxSnapshot[] = [];
  readonly #redo: XlsxSnapshot[] = [];
  #serial = 0;

  get revision(): string {
    return `snap:${this.#serial}`;
  }

  /** 편집 직전 상태를 쌓는다. 새 편집은 다시 실행 스택을 비운다. */
  push(snapshot: XlsxSnapshot): void {
    this.#undo.push(snapshot);
    if (this.#undo.length > HISTORY_DEPTH) this.#undo.shift();
    this.#redo.length = 0;
    this.#serial += 1;
  }

  state(): HistoryState {
    return {
      canUndo: this.#undo.length > 0,
      canRedo: this.#redo.length > 0,
      undoDepth: this.#undo.length,
      redoDepth: this.#redo.length,
      revision: this.revision,
    };
  }

  undo(current: XlsxSnapshot): XlsxUndoRedoResult {
    const previous = this.#undo.pop();
    if (previous === undefined) {
      return {
        ok: false,
        direction: 'undo',
        revisionBefore: this.revision,
        revisionAfter: this.revision,
        changedParts: [],
        history: this.state(),
        error: { code: 'NOTHING_TO_UNDO', message: '되돌릴 편집이 없습니다.' },
      };
    }
    this.#redo.push(current);
    this.#serial += 1;
    return {
      ok: true,
      direction: 'undo',
      revisionBefore: current.label,
      revisionAfter: previous.label,
      changedParts: [],
      history: this.state(),
      snapshot: previous,
    };
  }

  redo(current: XlsxSnapshot): XlsxUndoRedoResult {
    const next = this.#redo.pop();
    if (next === undefined) {
      return {
        ok: false,
        direction: 'redo',
        revisionBefore: this.revision,
        revisionAfter: this.revision,
        changedParts: [],
        history: this.state(),
        error: { code: 'NOTHING_TO_REDO', message: '다시 실행할 편집이 없습니다.' },
      };
    }
    this.#undo.push(current);
    this.#serial += 1;
    return {
      ok: true,
      direction: 'redo',
      revisionBefore: current.label,
      revisionAfter: next.label,
      changedParts: [],
      history: this.state(),
      snapshot: next,
    };
  }

  clear(): void {
    this.#undo.length = 0;
    this.#redo.length = 0;
    this.#serial += 1;
  }
}

/** 빈 히스토리 상태(문서를 열기 전). */
export function emptyHistory(): HistoryState {
  return { canUndo: false, canRedo: false, undoDepth: 0, redoDepth: 0, revision: 'snap:0' };
}
