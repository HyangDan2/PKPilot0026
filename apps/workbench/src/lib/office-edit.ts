/**
 * 엔진 편집 실행 — 트랜잭션이 열려 있으면 `*.transaction.apply`로 스테이징한다.
 *
 * `*.transaction.apply`의 반환값(`TransactionApplyValue`)은 계약 `ExecutionResult`가 아니라
 * **안쪽 함수의 값**(`result`)과 바뀐 파트·리비전을 담은 래퍼다. 이전 구현은 래퍼를
 * `ExecutionResult`처럼 읽어(`nested.ok`) 실제 편집이 성공했는데도 결과를 실패처럼 돌려주었고,
 * 호출부가 `result.error.code`를 읽다 예외를 던져 **저장 배지(dirty) 갱신이 빠졌다**(R1.1 Q11/D3).
 * 여기서 래퍼를 정확히 `ExecutionResult`로 복원한다.
 */
import type { ExecutionResult, ExecutionMeta, HistoryOptions } from '@pkpilot0026/contracts';

import type { OfficeDocument } from './office';

/** 워크벤치 편집 op 하나 — App의 `runOfficeOps`가 히스토리 힌트와 함께 실행한다. */
export interface OfficeOp {
  readonly functionId: string;
  readonly request: unknown;
  readonly label: string;
  readonly targetRef?: string;
  readonly mergeKey?: string;
}

export interface OfficeOpsOutcome {
  readonly ok: boolean;
  readonly results: readonly ExecutionResult<unknown>[];
  readonly error?: { readonly code: string; readonly message: string };
}

export type RunOfficeOps = (ops: readonly OfficeOp[]) => Promise<OfficeOpsOutcome>;

/** `*.transaction.apply` 계약 반환값(pptx·docx `TransactionApplyValue`와 같은 모양). */
export interface TransactionApplyValue {
  readonly transactionId?: string;
  readonly operationId?: string;
  readonly functionId?: string;
  readonly result?: unknown;
  readonly changedParts?: readonly string[];
  readonly revision?: string;
}

export async function applyOfficeEdit(
  doc: OfficeDocument,
  transactionId: string | null,
  functionId: string,
  request: unknown,
  history?: HistoryOptions,
): Promise<ExecutionResult<unknown>> {
  if (transactionId === null) return doc.execute(functionId, request, history);

  const applied = await doc.execute(`${doc.kind}.transaction.apply`, { transactionId, functionId, request });
  if (!applied.ok) {
    return { ...applied, meta: { ...applied.meta, functionId } };
  }
  const value = (applied.value ?? {}) as TransactionApplyValue;
  const meta: ExecutionMeta = {
    ...applied.meta,
    functionId,
    revisionAfter: value.revision ?? applied.meta.revisionAfter,
    changedParts: [...(value.changedParts ?? applied.meta.changedParts)],
  };
  return { ok: true, value: value.result, meta };
}
