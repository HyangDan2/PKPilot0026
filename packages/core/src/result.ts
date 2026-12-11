/**
 * 실행 봉투 생성기 — 엔진이 계약에 맞는 결과를 만들 때 쓰는 유일한 경로.
 *
 * 성공·실패 모두 `ExecutionMeta`를 갖고, `changedParts`는 "실제로 바이트가 달라진 파트"의
 * 정확한 목록이어야 한다. 이 모듈은 그 목록을 만들어 주지 않고, 넘겨받은 값을 그대로
 * 봉투에 넣는다(원천은 파트 매니페스트 diff 하나).
 */

import {
  COMMON_ERROR_CODES,
  errorDefinition,
  type DocumentType,
  type ErrorCode,
  type ExecutionMeta,
  type ExecutionResult,
  type OperationError,
  type UnsupportedFeatureReport,
} from '@pkpilot0026/contracts';

export function operationError(
  code: ErrorCode,
  message: string,
  extra: {
    partName?: string;
    object?: OperationError['object'];
    recoverable?: boolean;
    details?: Record<string, unknown>;
  } = {},
): OperationError {
  return {
    code,
    message,
    recoverable: extra.recoverable ?? errorDefinition(code).recoverable,
    ...(extra.partName ? { partName: extra.partName } : {}),
    ...(extra.object ? { object: extra.object } : {}),
    ...(extra.details ? { details: extra.details } : {}),
  };
}

export function unsupportedFeature(
  feature: string,
  options: { partName?: string; detail?: string; action?: UnsupportedFeatureReport['action'] } = {},
): UnsupportedFeatureReport {
  return {
    feature,
    action: options.action ?? 'preserved',
    ...(options.detail ? { detail: options.detail } : {}),
    ...(options.partName ? { partName: options.partName } : {}),
  };
}

export interface MetaInput {
  functionId: string;
  functionVersion: string;
  documentType: DocumentType;
  revisionBefore: string;
  /** 실제로 쓰지 않았으면 `revisionBefore`와 같아야 한다. */
  revisionAfter: string;
  bytesBefore: number;
  bytesAfter: number;
  durationMs: number;
  changedParts: string[];
  unsupported?: UnsupportedFeatureReport[];
}

export function metaFor(input: MetaInput): ExecutionMeta {
  return { ...input, unsupported: input.unsupported ?? [] };
}

/** 성공 봉투. `changedParts`가 비면 문서 바이트를 싣지 않는다. */
export function okResult<T>(
  value: T,
  meta: ExecutionMeta,
  document?: Uint8Array,
): ExecutionResult<T> {
  return document ? { ok: true, value, document, meta } : { ok: true, value, meta };
}

/** 실패 봉투 — 문서 바이트를 **싣지 않는다**. */
export function failResult<T>(error: OperationError, meta: ExecutionMeta): ExecutionResult<T> {
  return { ok: false, error, meta };
}

/** 오류 코드의 계약상 보증(문서 무변경 여부)을 조회한다. */
export function documentUnchangedOnError(code: ErrorCode): boolean {
  return errorDefinition(code).documentUnchanged;
}

/** 계약 오류 표 전체 (테스트가 CC 매핑에 쓴다). */
export const ERROR_TABLE = COMMON_ERROR_CODES;
