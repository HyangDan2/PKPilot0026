/**
 * Transaction · History 계약 (WO-0003A A305·A306).
 *
 * 트랜잭션은 **문서 상태 기계**다. UI에 종속적인 History Engine을 따로 만들지 않고
 * Common Engine(`core/DocumentKernel`)이 스테이징·커밋·중단·Undo/Redo를 소유한다
 * (워크오더 PART 4 “Transaction Contract”).
 *
 * 규칙:
 *  1. 성공한 변경만 Commit한다. 실패한 적용은 기존 Revision을 훼손하지 않는다.
 *  2. `commit()`은 스테이징된 변경 전체를 **하나의 Undo 단위**로 만든다.
 *  3. `abort()`는 트랜잭션 시작 시점의 파트·리비전을 그대로 복원한다.
 *  4. Undo/Redo는 유효한 문서 상태(파트 + 리비전)를 복원한다.
 *  5. Stale Revision·무효 객체 참조는 명시적으로 거부한다 — 성공 응답으로 바꾸지 않는다.
 */

import type { ErrorCode, OperationError } from './errors.js';

export type TransactionState = 'open' | 'committed' | 'aborted';

/** 트랜잭션에 적용된 명령 하나의 기록. */
export interface TransactionStagingEntry {
  readonly operationId: string;
  readonly functionId: string;
  readonly ok: boolean;
  readonly revisionAfter: string;
  readonly changedParts: readonly string[];
  readonly error?: OperationError;
}

export interface TransactionStatus {
  readonly transactionId: string;
  readonly state: TransactionState;
  /** 트랜잭션을 시작한 문서 리비전. */
  readonly baseRevision: string;
  /** 지금까지 스테이징된 결과의 현재 리비전. */
  readonly currentRevision: string;
  readonly staged: readonly TransactionStagingEntry[];
  readonly stagedCount: number;
  readonly failedCount: number;
  readonly changedParts: readonly string[];
}

export interface TransactionCommitResult {
  readonly ok: boolean;
  readonly transactionId: string;
  readonly state: TransactionState;
  readonly revisionBefore: string;
  readonly revisionAfter: string;
  readonly changedParts: readonly string[];
  readonly operations: number;
  readonly failedOperations: number;
  /** 커밋이 새 Undo 단위를 만들었는가(변경 0이면 false). */
  readonly undoPointCreated: boolean;
}

/** 되돌리기/다시하기 스택의 상태. */
export interface HistoryState {
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly undoDepth: number;
  readonly redoDepth: number;
  readonly revision: string;
}

export interface HistoryStep {
  /** 0 = 열었을 때의 상태. */
  readonly step: number;
  readonly revision: string;
  readonly bytes: number;
}

export interface UndoRedoResult {
  readonly ok: boolean;
  readonly direction: 'undo' | 'redo';
  readonly revisionBefore: string;
  readonly revisionAfter: string;
  readonly changedParts: readonly string[];
  readonly history: HistoryState;
  readonly error?: { readonly code: ErrorCode; readonly message: string };
}

/** 배치 원자성 결과 — 실패·건너뜀을 성공으로 바꾸지 않는다. */
export interface BatchExecutionSummary {
  readonly batchId: string;
  readonly atomicity: 'all-or-nothing' | 'best-effort';
  readonly conflictScope: 'object' | 'part';
  readonly committed: boolean;
  readonly revisionBefore: string;
  readonly revisionAfter: string;
  readonly changedParts: readonly string[];
  /** 실행하지 않은 operationId(원자성 실패로 중단된 나머지). */
  readonly skipped: readonly string[];
}
