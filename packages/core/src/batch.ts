/**
 * 배치 실행 — WO-0003A A305.
 *
 * 원자성은 **바깥 스냅샷 하나**로 보장한다. 개별 명령은 커널이 이미 실패 시 스스로
 * 롤백하므로, all-or-nothing 배치에서는 첫 실패에서 바깥 스냅샷까지 복원한다.
 * 배치가 남긴 전체 변경은 커밋 시 하나의 Undo 단위가 된다(A306 연결).
 *
 * 충돌 검사는 실행 **전에** 한다:
 *  - `object`: 같은 객체를 두 명령이 건드리면 `BATCH_CONFLICT`
 *  - `part`  : 같은 파트를 두 명령이 건드리면 `BATCH_CONFLICT`
 * 충돌한 배치는 아무것도 쓰지 않고, 각 명령에 같은 오류를 돌려준다.
 *
 * WO-0006A A610 — 생성 연산(`pptx.slide.add`·`pptx.slide.duplicate`)은 기존 파트를
 * 대상으로 삼지 않으므로 'part' 충돌 키를 엔진이 비운다. 두 장 추가는 순서가 바뀌어도
 * 결과가 같고, 삭제·이동처럼 기존 인덱스 주소를 무효화하지 않는다.
 */

import type {
  BatchExecutionSummary,
  BatchResult,
  ExecutionResult,
  ExecutionMeta,
  HistoryOptions,
  UnsupportedFeatureReport,
} from '@pkpilot0026/contracts';

import {
  DocumentKernel,
  digestParts,
  diffPartDigests,
  type KernelOperation,
  type KernelSnapshot,
} from './document.js';
import { metaFor } from './result.js';
import { operationError, failResult } from './result.js';

export interface KernelBatchEntry {
  operationId: string;
  functionId: string;
  operation: KernelOperation<unknown, unknown>;
  request: unknown;
  expectedRevision?: string;
}

export interface KernelBatchRequest {
  batchId: string;
  atomicity: 'all-or-nothing' | 'best-effort';
  conflictScope: 'object' | 'part';
  entries: KernelBatchEntry[];
  /** 명령이 건드릴 객체/파트 키. 충돌 검사·중복 제거에 쓴다. */
  keysOf: (entry: KernelBatchEntry) => string[];
}

export interface KernelBatchMeta {
  functionId: string;
  functionVersion: string;
  unsupported: () => UnsupportedFeatureReport[];
  /** R1.1 — 배치 커밋 단위에 붙일 선택 메타데이터(라벨·대상 ref). 닫힌 단위(병합 없음). */
  history?: HistoryOptions;
}

export interface KernelBatchOutcome {
  result: BatchResult<unknown>;
  summary: BatchExecutionSummary;
}

function metaForEntry(
  kernel: DocumentKernel,
  entry: KernelBatchEntry,
  changedParts: string[] = [],
  unsupported: () => UnsupportedFeatureReport[],
): ExecutionMeta {
  return metaFor({
    functionId: entry.functionId,
    // 버전 표기 규칙(ENGINE_API §2.3) — 함수 하나의 버전은 그 연산이 선언한 값을 그대로 싣는다.
    functionVersion: entry.operation.functionVersion,
    documentType: kernel.format,
    revisionBefore: kernel.revision.revision,
    revisionAfter: kernel.revision.revision,
    bytesBefore: kernel.revision.byteLength,
    bytesAfter: kernel.revision.byteLength,
    durationMs: 0,
    changedParts,
    unsupported: unsupported(),
  });
}

/**
 * 배치 하나를 실행한다. 반환값은 계약 `BatchResult`와 요약이다.
 * 실패·건너뜀은 성공으로 바꾸지 않는다.
 */
export function executeKernelBatch(
  kernel: DocumentKernel,
  request: KernelBatchRequest,
  meta: KernelBatchMeta,
): KernelBatchOutcome {
  // 종료 조건 #7 — 배치 실행은 열린 병합 체인을 끊는다.
  kernel.closeMergeChain();
  const revisionBefore = kernel.revision.revision;
  const outer: KernelSnapshot = kernel.snapshot();
  const digestsBefore = digestParts(outer.parts);

  // 1) 충돌 검사 — 같은 객체/파트를 두 번 건드리면 실행하지 않는다.
  const seen = new Map<string, number>();
  const conflicts: Array<{ index: number; key: string; other: number }> = [];
  request.entries.forEach((entry, index) => {
    for (const key of request.keysOf(entry)) {
      const previous = seen.get(key);
      if (previous !== undefined && previous !== index) {
        conflicts.push({ index, key, other: previous });
      } else if (previous === undefined) {
        seen.set(key, index);
      }
    }
  });

  if (conflicts.length > 0) {
    const results: ExecutionResult<unknown>[] = request.entries.map((entry, index) => {
      const conflict = conflicts.find((candidate) => candidate.index === index);
      const error = operationError('BATCH_CONFLICT', conflict
        ? `배치 충돌: ${conflict.key} (operation ${request.entries[conflict.other]?.operationId ?? '?'})`
        : '배치 충돌로 실행되지 않았다', { details: { batchId: request.batchId } });
      return failResult<unknown>(error, metaForEntry(kernel, entry, [], meta.unsupported));
    });
    const summary: BatchExecutionSummary = {
      batchId: request.batchId,
      atomicity: request.atomicity,
      conflictScope: request.conflictScope,
      committed: false,
      revisionBefore,
      revisionAfter: kernel.revision.revision,
      changedParts: [],
      skipped: [],
    };
    return {
      result: {
        batchId: request.batchId,
        results,
        committed: false,
        revisionBefore,
        revisionAfter: kernel.revision.revision,
        changedParts: [],
        skipped: [],
      },
      summary,
    };
  }

  // 2) 실행 — 실패 시 all-or-nothing은 바깥 스냅샷으로 되돌린다.
  const results: ExecutionResult<unknown>[] = [];
  const skipped: string[] = [];
  let aborted = false;

  for (const [index, entry] of request.entries.entries()) {
    if (aborted) {
      skipped.push(entry.operationId);
      results.push(
        failResult<unknown>(
          operationError('BATCH_CONFLICT', '앞선 명령 실패로 실행되지 않았다', {
            details: { batchId: request.batchId, operationIndex: index },
          }),
          metaForEntry(kernel, entry, [], meta.unsupported),
        ),
      );
      continue;
    }
    const result = kernel.execute(entry.operation, entry.request, {
      ...(entry.expectedRevision ? { expectedRevision: entry.expectedRevision } : {}),
      recordHistory: false,
    });
    results.push(result);
    if (!result.ok && request.atomicity === 'all-or-nothing') aborted = true;
  }

  if (aborted) {
    kernel.restore(outer);
    return {
      result: {
        batchId: request.batchId,
        results,
        committed: false,
        revisionBefore,
        revisionAfter: kernel.revision.revision,
        changedParts: [],
        skipped,
      },
      summary: {
        batchId: request.batchId,
        atomicity: request.atomicity,
        conflictScope: request.conflictScope,
        committed: false,
        revisionBefore,
        revisionAfter: kernel.revision.revision,
        changedParts: [],
        skipped,
      },
    };
  }

  const diff = diffPartDigests(digestsBefore, kernel.parts());
  const changedParts = [...diff.added, ...diff.removed, ...diff.changed].sort();
  const applied = results.filter((result) => result.ok).length;
  const committed = request.atomicity === 'all-or-nothing' ? applied === request.entries.length : applied > 0;
  if (committed && changedParts.length > 0) kernel.recordUndoPoint(outer, meta.history);

  const revisionAfter = kernel.revision.revision;
  const summary: BatchExecutionSummary = {
    batchId: request.batchId,
    atomicity: request.atomicity,
    conflictScope: request.conflictScope,
    committed,
    revisionBefore,
    revisionAfter,
    changedParts,
    skipped,
  };
  return {
    result: {
      batchId: request.batchId,
      results,
      committed,
      revisionBefore,
      revisionAfter,
      changedParts,
      skipped,
    },
    summary,
  };
}
