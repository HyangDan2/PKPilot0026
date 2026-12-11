/**
 * OPC 계층의 구조화 예외.
 *
 * 엔진은 이 예외를 잡아 계약 봉투(`ExecutionResult`)로 변환한다. `code`는 반드시
 * `@pkpilot0026/contracts`의 `ErrorCode`다 — 문자열을 새로 만들지 않는다.
 */

import type { ErrorCode, OperationError } from '@pkpilot0026/contracts';

export class PackageError extends Error {
  readonly code: ErrorCode;
  readonly partName: string | undefined;
  readonly details: Record<string, unknown> | undefined;
  readonly object: OperationError['object'] | undefined;

  constructor(
    code: ErrorCode,
    message: string,
    options: { partName?: string; details?: Record<string, unknown>; object?: OperationError['object'] } = {},
  ) {
    super(message);
    this.name = 'PackageError';
    this.code = code;
    this.partName = options.partName;
    this.details = options.details;
    this.object = options.object;
  }
}

export function asPackageError(error: unknown, fallback: ErrorCode = 'INTERNAL'): PackageError {
  if (error instanceof PackageError) return error;
  const message = error instanceof Error ? error.message : String(error);
  return new PackageError(fallback, message);
}
