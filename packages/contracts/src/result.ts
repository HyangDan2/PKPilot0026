/**
 * 실행 결과 봉투 · 배치 · 트랜잭션 계약.
 *
 * 모든 호출은 `ExecutionResult`를 돌려주고, 성공·실패 모두 `meta`를 갖는다.
 * `meta.changedParts`는 **실제로 바이트가 달라진 파트의 정확한 목록**이며, 이 목록
 * 밖의 파트는 바이트 동일이 보증된다.
 */

import type { DocumentType } from './format.js';
import type { DocumentRevision } from './identity.js';
import type { ErrorCode, OperationError } from './errors.js';
import type { UnsupportedFeatureReport } from './capability.js';
import type {
  TransactionCommitResult,
  TransactionState,
  TransactionStatus,
} from './transaction.js';

export interface ExecutionMeta {
  functionId: string;
  functionVersion: string;
  documentType: DocumentType;
  revisionBefore: string;
  revisionAfter: string;
  bytesBefore: number;
  bytesAfter: number;
  durationMs: number;
  /** 불변식: 여기 없는 파트는 입력과 바이트 동일. */
  changedParts: string[];
  unsupported: UnsupportedFeatureReport[];
}

export type ExecutionResult<T> =
  | { ok: true; value: T; document?: Uint8Array; meta: ExecutionMeta }
  | { ok: false; error: OperationError; meta: ExecutionMeta };

/* ------------------------------------------------------------------------- */
/* 배치                                                                       */
/* ------------------------------------------------------------------------- */

export type BatchAtomicity = 'all-or-nothing' | 'best-effort';

export interface BatchOperation<Req> {
  operationId: string;
  request: Req;
  /** 객체 단위 낙관적 잠금. 값이 다르면 `STALE_REVISION`. */
  expectedRevision?: string;
}

export interface BatchRequest<Req> {
  batchId: string;
  operations: BatchOperation<Req>[];
  atomicity: BatchAtomicity;
  /** `object` = 같은 객체 충돌, `part` = 같은 파트 충돌을 `BATCH_CONFLICT`로 본다.
   *  엔진 기본값은 `'object'`다(요청 스키마는 `operations`만 필수). */
  conflictScope: 'object' | 'part';
}

export interface BatchResult<Res> {
  batchId: string;
  /** `results[i]`는 보낸 `operations[i]`의 결과다(순서 보장 — WO-0006A 문서화). */
  results: ExecutionResult<Res>[];
  /** 불변식: `all-or-nothing`이면 전부 성공했거나 아무것도 쓰이지 않았다. */
  committed: boolean;
  revisionBefore: string;
  revisionAfter: string;
  changedParts: string[];
  /** WO-0003A: 원자성 실패로 실행하지 않은 operationId. */
  skipped?: string[];
}

/* ------------------------------------------------------------------------- */
/* 트랜잭션 (WO-0003A A306의 계약 자리)                                       */
/* ------------------------------------------------------------------------- */

export interface TransactionCommit {
  ok: boolean;
  revision: string;
  changedParts: string[];
  /** WO-0003A: 커밋 상세(있으면). */
  detail?: TransactionCommitResult;
}

/**
 * 스테이징 → 커밋/중단. `apply`는 문서에 쓰지 않고 스테이징만 한다.
 * 실패한 명령은 기존 리비전을 훼손하지 않고, `abort()`는 원본 바이트를 복원한다.
 *
 * WO-0003A에서 `state`·`status()`를 **선택** 멤버로 추가했다 — 기존 구현은 그대로 동작한다.
 */
export interface Transaction {
  transactionId: string;
  readonly state?: TransactionState;
  apply<Req, Res>(operationId: string, request: Req): Promise<ExecutionResult<Res>>;
  /** `apply`의 별칭 — 스테이징만 한다는 의미를 드러내는 이름. */
  stage?<Req, Res>(operationId: string, request: Req): Promise<ExecutionResult<Res>>;
  commit(): Promise<TransactionCommit>;
  abort(): Promise<void>;
  status?(): TransactionStatus;
}

/** 리비전 비교 도우미 — 문자열 비교로 충분하도록 형식을 고정했다. */
export function isSameRevision(a: DocumentRevision | string, b: DocumentRevision | string): boolean {
  return (typeof a === 'string' ? a : a.revision) === (typeof b === 'string' ? b : b.revision);
}

/** 오류 코드가 문서를 바꾸지 않았음을 보증하는지. */
export function unchangedOnError(code: ErrorCode, table: readonly { code: ErrorCode; documentUnchanged: boolean }[]): boolean {
  return table.find((entry) => entry.code === code)?.documentUnchanged ?? false;
}
