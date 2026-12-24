/**
 * R2.0 Office MCP Module — 오류 단일 정본.
 *
 * 세 출처를 한 표로 모은다:
 *  1. `engine`  — Office Common Engine 계약 `COMMON_ERROR_CODES` (실패 시 문서 무변경).
 *  2. `office-mcp-module` — 모듈 자체의 정책·파일·세션·리비전 오류.
 *  3. `mcpilot0001` — frozen 플랫폼(`@mcpilot/contracts` ErrorCode)이 핸들러 앞뒤에서 내는 오류.
 *
 * 모든 오류는 `isError: true` + `content[0].text`의 JSON
 * `{ code, message, details?, recoverable?, documentUnchanged? }`로 나간다 — 성공 위장 없음.
 */

import { COMMON_ERROR_CODES, type ErrorCode } from '@pkpilot0026/contracts';

import type { OfficeContentBlock, OfficeToolResult } from './types.js';

/** 모듈이 직접 발급하는 오류 코드. */
export type OfficeModuleErrorCode =
  | 'PERMISSION_DENIED'
  | 'APPROVAL_REQUIRED'
  | 'WORKSPACE_NOT_FOUND'
  | 'PATH_OUTSIDE_WORKSPACE'
  | 'FILE_NOT_FOUND'
  | 'FILE_EXISTS'
  | 'UNSUPPORTED_FORMAT'
  | 'DOCUMENT_NOT_FOUND'
  | 'DOCUMENT_EXISTS'
  | 'SESSION_MISMATCH'
  | 'REVISION_REQUIRED'
  | 'EXTERNAL_MODIFICATION'
  | 'SAVE_FAILED'
  | 'TOOL_CANCELLED';

/** `MCPilot0001` 플랫폼(`@mcpilot/contracts` ErrorCode)이 내는 코드 중 이 모듈 경로에 닿는 것. */
export type OfficePlatformErrorCode =
  | 'TOOL_NOT_FOUND'
  | 'INVALID_ARGUMENTS'
  | 'TOOL_HANDLER_ERROR'
  | 'TOOL_TIMEOUT'
  | 'TOOL_CANCELLED'
  | 'TOOL_NOT_ALLOWED'
  | 'OUTPUT_SCHEMA_MISMATCH'
  | 'PAYLOAD_TOO_LARGE'
  | 'SESSION_EXPIRED'
  | 'UNAUTHORIZED';

export type OfficeErrorCode = ErrorCode | OfficeModuleErrorCode | OfficePlatformErrorCode;

export interface OfficeErrorDefinition {
  readonly code: OfficeErrorCode;
  readonly source: 'engine' | 'office-mcp-module' | 'mcpilot0001';
  readonly recoverable: boolean;
  readonly documentUnchanged: boolean;
  readonly summary: string;
}

const MODULE_ERRORS: readonly OfficeErrorDefinition[] = [
  {
    code: 'PERMISSION_DENIED',
    source: 'office-mcp-module',
    recoverable: false,
    documentUnchanged: true,
    summary: '권한 정책이 이 도구(또는 배치 내 하위 명령)를 deny로 거부했다.',
  },
  {
    code: 'APPROVAL_REQUIRED',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: 'ask 권한 도구를 실행하려면 host 승인이 필요하다(미승인·훅 없음·훅 예외).',
  },
  {
    code: 'WORKSPACE_NOT_FOUND',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: 'host가 허용 목록에 등록하지 않은 workspace이거나 루트를 사용할 수 없다.',
  },
  {
    code: 'PATH_OUTSIDE_WORKSPACE',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: '허용 workspace 밖 경로·상위 탐색·심볼릭 링크·잘못된 상대 경로를 거부했다.',
  },
  {
    code: 'FILE_NOT_FOUND',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: '열려는 파일이 허용 workspace 안에 없다.',
  },
  {
    code: 'FILE_EXISTS',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: '새 문서 생성 대상 경로에 이미 파일이 있다(덮어쓰지 않는다).',
  },
  {
    code: 'UNSUPPORTED_FORMAT',
    source: 'office-mcp-module',
    recoverable: false,
    documentUnchanged: true,
    summary: '파일 내용이 PPTX·DOCX·XLSX OPC 패키지가 아니다.',
  },
  {
    code: 'DOCUMENT_NOT_FOUND',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: '이 세션에 열린 문서가 없다(office_document_open/create 먼저).',
  },
  {
    code: 'DOCUMENT_EXISTS',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: '같은 documentId가 이미 이 세션에 열려 있다.',
  },
  {
    code: 'SESSION_MISMATCH',
    source: 'office-mcp-module',
    recoverable: false,
    documentUnchanged: true,
    summary: '다른 MCP 세션에 바인딩된 문서다 — 접근을 거부한다.',
  },
  {
    code: 'REVISION_REQUIRED',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: 'mutation 도구(저장 포함)는 expectedRevision으로 대상을 지정해야 한다.',
  },
  {
    code: 'EXTERNAL_MODIFICATION',
    source: 'office-mcp-module',
    recoverable: false,
    documentUnchanged: true,
    summary: '열기/마지막 저장 이후 디스크 파일이 외부에서 바뀌었다(원본 digest 불일치) — 덮어쓰지 않는다.',
  },
  {
    code: 'SAVE_FAILED',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: '파일 쓰기 실패. 임시 파일 + rename이라 기존 파일은 바이트 그대로 보존된다.',
  },
  {
    code: 'TOOL_CANCELLED',
    source: 'office-mcp-module',
    recoverable: true,
    documentUnchanged: true,
    summary: '취소 신호로 실행 전 중단했다(문서 무변경).',
  },
];

const PLATFORM_ERRORS: readonly OfficeErrorDefinition[] = [
  { code: 'TOOL_NOT_FOUND', source: 'mcpilot0001', recoverable: false, documentUnchanged: true, summary: '등록되지 않은 도구 이름이다.' },
  { code: 'INVALID_ARGUMENTS', source: 'mcpilot0001', recoverable: true, documentUnchanged: true, summary: '도구 인자가 inputSchema(Ajv 2020-12)를 만족하지 않는다.' },
  { code: 'TOOL_HANDLER_ERROR', source: 'mcpilot0001', recoverable: false, documentUnchanged: true, summary: '핸들러가 isError 결과 또는 예외를 냈다(content에 도메인 코드).' },
  { code: 'TOOL_TIMEOUT', source: 'mcpilot0001', recoverable: true, documentUnchanged: true, summary: '도구 실행이 시간 한도를 넘었다.' },
  { code: 'TOOL_NOT_ALLOWED', source: 'mcpilot0001', recoverable: false, documentUnchanged: true, summary: '플랫폼 접근 정책이 이 도구를 허용하지 않았다.' },
  { code: 'OUTPUT_SCHEMA_MISMATCH', source: 'mcpilot0001', recoverable: false, documentUnchanged: true, summary: 'structuredContent가 도구 outputSchema와 맞지 않는다.' },
  { code: 'PAYLOAD_TOO_LARGE', source: 'mcpilot0001', recoverable: false, documentUnchanged: true, summary: '메시지가 최대 페이로드(1 MiB)를 넘었다.' },
  { code: 'SESSION_EXPIRED', source: 'mcpilot0001', recoverable: true, documentUnchanged: true, summary: 'HTTP 세션이 만료됐다.' },
  { code: 'UNAUTHORIZED', source: 'mcpilot0001', recoverable: false, documentUnchanged: true, summary: 'HTTP Bearer 인증이 없다/틀렸다.' },
];

/** 오류 단일 표 — 엔진 → 모듈 → 플랫폼 순. */
export const OFFICE_ERROR_DEFINITIONS: readonly OfficeErrorDefinition[] = [
  ...COMMON_ERROR_CODES.map(
    (entry): OfficeErrorDefinition => ({
      code: entry.code,
      source: 'engine',
      recoverable: entry.recoverable,
      documentUnchanged: entry.documentUnchanged,
      summary: entry.summary,
    }),
  ),
  ...MODULE_ERRORS,
  ...PLATFORM_ERRORS.filter((entry) => entry.code !== 'TOOL_CANCELLED'),
];

const ERROR_INDEX = new Map<string, OfficeErrorDefinition>(
  OFFICE_ERROR_DEFINITIONS.map((entry) => [entry.code, entry]),
);

export function officeErrorDefinition(code: string): OfficeErrorDefinition | undefined {
  return ERROR_INDEX.get(code);
}

/** 핸들러 내부에서 던지고 경계에서 오류 결과로 바꾸는 구조화 오류. */
export class OfficeModuleError extends Error {
  readonly code: OfficeModuleErrorCode | ErrorCode;
  readonly details: Record<string, unknown> | undefined;

  constructor(code: OfficeModuleErrorCode | ErrorCode, message: string, details?: Record<string, unknown>) {
    super(message);
    this.name = 'OfficeModuleError';
    this.code = code;
    this.details = details;
  }
}

export interface OfficeErrorPayload {
  status?: 'error';
  code: string;
  message: string;
  recoverable: boolean;
  documentUnchanged: boolean;
  details?: Record<string, unknown>;
}

/** 구조화 오류 payload — content[0].text에 그대로 JSON으로 실린다. */
export function officeErrorPayload(
  code: string,
  message: string,
  details?: Record<string, unknown>,
): OfficeErrorPayload {
  const definition = officeErrorDefinition(code);
  return {
    status: 'error',
    code,
    message,
    recoverable: definition?.recoverable ?? false,
    documentUnchanged: definition?.documentUnchanged ?? true,
    ...(details && Object.keys(details).length > 0 ? { details } : {}),
  };
}

/** `isError: true` 결과 — 성공으로 위장하지 않는다. */
export function officeErrorResult(
  code: string,
  message: string,
  details?: Record<string, unknown>,
): OfficeToolResult<never> {
  const payload = officeErrorPayload(code, message, details);
  const content: OfficeContentBlock[] = [{ type: 'text', text: JSON.stringify(payload) }];
  return { isError: true, content };
}

/**
 * 예상 밖 예외를 오류 코드로 정규화한다.
 * `PackageError`처럼 `code`가 계약/모듈 코드인 경우 보존하고, 아니면 `INTERNAL`.
 */
export function normalizeThrownError(error: unknown): { code: string; message: string; details?: Record<string, unknown> } {
  if (error instanceof OfficeModuleError) {
    return {
      code: error.code,
      message: error.message,
      ...(error.details ? { details: error.details } : {}),
    };
  }
  const candidate = error as { code?: unknown; message?: unknown; details?: unknown } | undefined;
  const message = error instanceof Error ? error.message : String(error);
  if (typeof candidate?.code === 'string' && officeErrorDefinition(candidate.code)) {
    const details =
      candidate.details && typeof candidate.details === 'object' && !Array.isArray(candidate.details)
        ? (candidate.details as Record<string, unknown>)
        : undefined;
    return { code: candidate.code, message, ...(details ? { details } : {}) };
  }
  return { code: 'INTERNAL', message };
}
