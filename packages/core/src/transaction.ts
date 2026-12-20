/**
 * 트랜잭션 관리자 — WO-0003A A306.
 *
 * `DocumentKernel` 위의 얇은 상태 기계다. 문서 연산은 전부 커널에 위임하고, 여기서는
 * 스테이징·커밋·중단 경계만 관리한다. 그래서 PPTX·DOCX가 같은 트랜잭션 의미를 쓰고,
 * 워크벤치·CLI·향후 MCP가 같은 표면을 재사용한다.
 *
 * 핵심 규칙:
 *  - `apply`는 즉시 파트에 반영되지만 **Undo 스택에는 들어가지 않는다**(스테이징).
 *  - 실패한 `apply`는 커널이 스냅샷 복원하므로 이전 스테이징을 훼손하지 않는다.
 *  - `commit`이 변경 전체를 하나의 Undo 단위로 만든다.
 *  - `abort`는 시작 스냅샷(파트·리비전·바이트)을 그대로 복원한다.
 */

import type {
  ExecutionResult,
  HistoryOptions,
  Transaction,
  TransactionCommit,
  TransactionCommitResult,
  TransactionStagingEntry,
  TransactionStatus,
} from '@pkpilot0026/contracts';

import { DocumentKernel, type KernelOperation, type KernelSnapshot } from './document.js';

/** 오류 코드가 붙은 예외 — 엔진이 계약 오류로 해석한다. */
function kernelFailure(code: 'INVALID_REQUEST' | 'STALE_REVISION', message: string): never {
  throw Object.assign(new Error(message), { code, recoverable: code === 'STALE_REVISION' });
}

interface TransactionStateRecord {
  id: string;
  state: 'open' | 'committed' | 'aborted';
  base: KernelSnapshot;
  baseRevision: string;
  lastRevision: string;
  staged: TransactionStagingEntry[];
  changedParts: Set<string>;
}

/**
 * 문서 하나의 트랜잭션 관리자. 엔진 세션이 하나씩 소유한다.
 *
 * `transactionId`는 리비전 앞부분 + **문서별** 일련번호로 만든다(감사 로그에서 문서와 상관
 * 가능). 일련번호를 모듈 전역에 두면 같은 문서를 같은 순서로 다뤄도 프로세스가 몇 개의
 * 문서를 열었는지에 따라 id가 달라져 런타임 패리티(A503)가 깨진다 — 문서 단위로 센다.
 */
export class TransactionManager {
  private readonly kernel: DocumentKernel;
  private readonly records = new Map<string, TransactionStateRecord>();
  private counter = 0;

  constructor(kernel: DocumentKernel) {
    this.kernel = kernel;
  }

  begin(): TransactionStatus {
    // 종료 조건 #7 — 트랜잭션 시작은 열린 병합 체인을 끊는다.
    this.kernel.closeMergeChain();
    this.counter += 1;
    const base = this.kernel.snapshot();
    const id = `tx:${this.kernel.revision.revision.slice('sha256:'.length, 'sha256:'.length + 12)}:${this.counter}`;
    const record: TransactionStateRecord = {
      id,
      state: 'open',
      base,
      baseRevision: this.kernel.revision.revision,
      lastRevision: this.kernel.revision.revision,
      staged: [],
      changedParts: new Set(),
    };
    this.records.set(id, record);
    return this.statusOf(record);
  }

  /**
   * 문서에 스테이징한다. 성공한 변경은 즉시 파트에 남지만 Undo 단위는 커밋에서 만든다.
   * 실패는 `ok:false`로 돌려주고 기존 스테이징을 유지한다.
   */
  apply<Req, Res>(
    transactionId: string,
    operationId: string,
    operation: KernelOperation<Req, Res>,
    request: Req,
    options: { expectedRevision?: string } = {},
  ): ExecutionResult<Res> {
    const record = this.requireOpen(transactionId);
    // 종료 조건 #7 — 트랜잭션 적용은 닫힌 단위다(병합하지 않는다).
    this.kernel.closeMergeChain();
    if (this.kernel.revision.revision !== record.lastRevision) {
      kernelFailure(
        'STALE_REVISION',
        `트랜잭션 시작 뒤 문서가 바뀌었다(기대 ${record.lastRevision}, 현재 ${this.kernel.revision.revision})`,
      );
    }
    const result = this.kernel.execute(operation, request, {
      ...(options.expectedRevision ? { expectedRevision: options.expectedRevision } : {}),
      recordHistory: false,
    });
    record.lastRevision = this.kernel.revision.revision;
    record.staged.push({
      operationId,
      functionId: operation.functionId,
      ok: result.ok,
      revisionAfter: result.meta.revisionAfter,
      changedParts: result.meta.changedParts,
      ...(result.ok ? {} : { error: result.error }),
    });
    for (const part of result.meta.changedParts) record.changedParts.add(part);
    return result;
  }

  commit(transactionId: string, history?: HistoryOptions): TransactionCommitResult {
    const record = this.requireOpen(transactionId);
    // 종료 조건 #7 — 트랜잭션 커밋은 병합하지 않는 닫힌 단위다.
    this.kernel.closeMergeChain();
    if (this.kernel.revision.revision !== record.lastRevision) {
      kernelFailure(
        'STALE_REVISION',
        `트랜잭션 시작 뒤 문서가 바뀌었다(기대 ${record.lastRevision}, 현재 ${this.kernel.revision.revision})`,
      );
    }
    const changedParts = [...record.changedParts].sort();
    const undoPointCreated = changedParts.length > 0;
    if (undoPointCreated) this.kernel.recordUndoPoint(record.base, history);
    record.state = 'committed';
    const revisionAfter = this.kernel.revision.revision;
    return {
      ok: true,
      transactionId,
      state: 'committed',
      revisionBefore: record.baseRevision,
      revisionAfter,
      changedParts,
      operations: record.staged.length,
      failedOperations: record.staged.filter((entry) => !entry.ok).length,
      undoPointCreated,
    };
  }

  abort(transactionId: string): TransactionCommitResult {
    const record = this.records.get(transactionId);
    if (!record) kernelFailure('INVALID_REQUEST', `트랜잭션 ${transactionId}이 없다`);
    if (record.state !== 'open') {
      kernelFailure('INVALID_REQUEST', `트랜잭션 ${transactionId}은 ${record.state} 상태라 중단할 수 없다`);
    }
    this.kernel.closeMergeChain();
    const revisionBefore = this.kernel.revision.revision;
    this.kernel.restore(record.base);
    record.state = 'aborted';
    return {
      ok: true,
      transactionId,
      state: 'aborted',
      revisionBefore,
      revisionAfter: this.kernel.revision.revision,
      changedParts: [],
      operations: record.staged.length,
      failedOperations: record.staged.filter((entry) => !entry.ok).length,
      undoPointCreated: false,
    };
  }

  status(transactionId: string): TransactionStatus {
    const record = this.records.get(transactionId);
    if (!record) kernelFailure('INVALID_REQUEST', `트랜잭션 ${transactionId}이 없다`);
    return this.statusOf(record);
  }

  /** 모든 트랜잭션의 요약(디버깅·CLI). */
  list(): TransactionStatus[] {
    return [...this.records.values()].map((record) => this.statusOf(record));
  }

  /** `Transaction` 계약 구현 — 세션 코드에서 직접 쓰는 편의 경로. */
  transaction(transactionId: string, operations: Map<string, KernelOperation<unknown, unknown>>): Transaction {
    const manager = this;
    return {
      transactionId,
      get state() {
        return manager.records.get(transactionId)?.state;
      },
      async apply<Req, Res>(operationId: string, request: Req): Promise<ExecutionResult<Res>> {
        const operation = operations.get(operationId);
        if (!operation) kernelFailure('INVALID_REQUEST', `트랜잭션에 등록되지 않은 함수 ${operationId}`);
        return manager.apply(transactionId, operationId, operation as KernelOperation<Req, Res>, request);
      },
      async commit(): Promise<TransactionCommit> {
        const detail = manager.commit(transactionId);
        return { ok: detail.ok, revision: detail.revisionAfter, changedParts: [...detail.changedParts], detail };
      },
      async abort(): Promise<void> {
        manager.abort(transactionId);
      },
      status() {
        return manager.status(transactionId);
      },
    };
  }

  private statusOf(record: TransactionStateRecord): TransactionStatus {
    return {
      transactionId: record.id,
      state: record.state,
      baseRevision: record.baseRevision,
      currentRevision: this.kernel.revision.revision,
      staged: record.staged.map((entry) => ({ ...entry })),
      stagedCount: record.staged.length,
      failedCount: record.staged.filter((entry) => !entry.ok).length,
      changedParts: [...record.changedParts].sort(),
    };
  }

  private requireOpen(transactionId: string): TransactionStateRecord {
    const record = this.records.get(transactionId);
    if (!record) kernelFailure('INVALID_REQUEST', `트랜잭션 ${transactionId}이 없다`);
    if (record.state !== 'open') {
      kernelFailure('INVALID_REQUEST', `트랜잭션 ${transactionId}은 ${record.state} 상태다`);
    }
    return record;
  }
}

/** 배치가 만든 변경을 하나의 Undo 단위로 확정한다(엔진·테스트 공용). */
export function commitUndoPoint(kernel: DocumentKernel, snapshot: KernelSnapshot): boolean {
  if (!kernel.hasChanges()) return false;
  kernel.recordUndoPoint(snapshot);
  return true;
}
