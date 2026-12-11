/**
 * 런타임 어댑터 계약 — WO-0005A A501/A506.
 *
 * Common Engine은 런타임을 모른다(`@pkpilot0026/contracts` · `core` · `opc` · 포맷 엔진은
 * DOM도 `node:fs`도 쓰지 않는다). 런타임별 차이는 **어댑터 하나**가 흡수한다:
 *
 *  - 파일 읽기/쓰기 (Node `fs`, 브라우저 File API·다운로드)
 *  - 어떤 엔진 집합을 싣는가
 *  - 실패를 어떤 런타임 오류로 보고하는가
 *
 * 같은 문서·같은 명령이면 어댑터가 달라도 결과는 같아야 한다(Runtime Parity Contract,
 * `packages/core/src/parity.ts`). 어댑터는 문서 연산을 **구현하지 않는다** — 엔진에 위임한다.
 */

import type { DocumentFormat, DocumentType } from './format.js';
import type { DocumentOpenOptions, OfficeEngine } from './engine.js';
import type { DocumentInventory } from './engine.js';
import type { ErrorCode } from './errors.js';
import type { DocumentSession } from './engine.js';

/** 엔진을 실제로 돌리는 실행 환경. */
export type RuntimeKind = 'node' | 'browser' | 'worker' | 'tauri-webview' | 'unknown';

/** 런타임이 제공하는 표면. 어댑터가 정직하게 보고한다(없는 기능을 흉내내지 않는다). */
export interface RuntimeCapabilities {
  /** 경로 문자열로 파일을 읽을 수 있는가. */
  readPath: boolean;
  /** 경로 문자열로 파일을 쓸 수 있는가. */
  writePath: boolean;
  /** OS 파일 선택 창을 띄울 수 있는가. */
  nativeFileDialog: boolean;
  /** 브라우저 다운로드를 트리거할 수 있는가. */
  download: boolean;
  /** Web Worker를 만들 수 있는가. */
  worker: boolean;
}

/** 런타임 자체의 실패 — 엔진 오류(`ErrorCode`)와 **구분**한다(A506). */
export type RuntimeErrorCode =
  | 'RUNTIME_IO_NOT_FOUND'
  | 'RUNTIME_IO_DENIED'
  | 'RUNTIME_IO_INVALID'
  | 'RUNTIME_INVALID_CONTAINER'
  | 'RUNTIME_UNSUPPORTED_FORMAT'
  | 'RUNTIME_UNAVAILABLE'
  | 'RUNTIME_INTERNAL';

export interface RuntimeErrorDefinition {
  code: RuntimeErrorCode;
  /** 실패가 일어난 단계. `engine`은 엔진 오류를 그대로 감싼 경우다. */
  stage: 'io' | 'format' | 'runtime' | 'engine';
  recoverable: boolean;
  /** 문서가 만들어지기 전/후 어느 쪽에서 실패했는가. */
  documentUnchanged: boolean;
  summary: string;
}

export const RUNTIME_ERROR_CODES: readonly RuntimeErrorDefinition[] = [
  {
    code: 'RUNTIME_IO_NOT_FOUND',
    stage: 'io',
    recoverable: true,
    documentUnchanged: true,
    summary: '경로가 없거나 읽을 수 없다(ENOENT).',
  },
  {
    code: 'RUNTIME_IO_DENIED',
    stage: 'io',
    recoverable: true,
    documentUnchanged: true,
    summary: '권한이 없어 읽기/쓰기가 거부됐다(EACCES/EPERM).',
  },
  {
    code: 'RUNTIME_IO_INVALID',
    stage: 'io',
    recoverable: true,
    documentUnchanged: true,
    summary: '경로가 디렉터리이거나 인자가 잘못됐다(EISDIR/EINVAL).',
  },
  {
    code: 'RUNTIME_INVALID_CONTAINER',
    stage: 'format',
    recoverable: true,
    documentUnchanged: true,
    summary: 'ZIP/OPC 컨테이너로 열 수 없다 — OOXML이 아니거나 잘렸다.',
  },
  {
    code: 'RUNTIME_UNSUPPORTED_FORMAT',
    stage: 'format',
    recoverable: true,
    documentUnchanged: true,
    summary: '런타임이 싣지 않은 엔진의 포맷이거나 OOXML이 아니다.',
  },
  {
    code: 'RUNTIME_UNAVAILABLE',
    stage: 'runtime',
    recoverable: true,
    documentUnchanged: true,
    summary: '이 런타임에서 지원하지 않는 표면이다(예: 브라우저에서 경로 쓰기).',
  },
  {
    code: 'RUNTIME_INTERNAL',
    stage: 'runtime',
    recoverable: false,
    documentUnchanged: true,
    summary: '어댑터 내부 실패. 엔진 오류가 아니다.',
  },
];

const RUNTIME_ERROR_INDEX: Readonly<Record<RuntimeErrorCode, RuntimeErrorDefinition>> = Object.fromEntries(
  RUNTIME_ERROR_CODES.map((definition) => [definition.code, definition]),
) as Record<RuntimeErrorCode, RuntimeErrorDefinition>;

export function runtimeErrorDefinition(code: RuntimeErrorCode): RuntimeErrorDefinition {
  return RUNTIME_ERROR_INDEX[code];
}

/** 어댑터가 돌려주는 구조화 런타임 오류. 엔진 오류는 `engineCode`로 함께 실린다. */
export interface RuntimeErrorReport {
  code: RuntimeErrorCode;
  stage: 'io' | 'format' | 'runtime' | 'engine';
  message: string;
  /** 이 실패를 낸 런타임. */
  runtime: RuntimeKind;
  /** 엔진 계약 오류를 감싼 경우 그 코드 — `stage: 'engine'`. */
  engineCode?: ErrorCode;
  recoverable: boolean;
  documentUnchanged: boolean;
  details?: Record<string, unknown>;
}

/** 문서 IO — 런타임이 제공할 때만 존재한다. */
export interface RuntimeIO {
  read(path: string): Promise<Uint8Array>;
  write(path: string, bytes: Uint8Array): Promise<void>;
  /** 크기·존재 확인(있으면). */
  stat?(path: string): Promise<{ exists: boolean; bytes: number }>;
}

/**
 * 런타임 어댑터. `engines`는 **같은 Common Engine**의 포맷별 표면이며, 런타임별로 다른
 * 엔진을 싣지 않는다(Runtime별 Engine Fork 금지).
 */
export interface RuntimeAdapter {
  readonly kind: RuntimeKind;
  readonly capabilities: RuntimeCapabilities;
  readonly engines: Readonly<Partial<Record<DocumentFormat, OfficeEngine>>>;
  /** 경로 기반 IO. 브라우저처럼 없는 런타임은 `null`. */
  readonly io: RuntimeIO | null;
  /** 이 런타임이 아는 포맷. */
  formats(): DocumentFormat[];
  open(format: DocumentType | DocumentFormat, input: Uint8Array, options?: DocumentOpenOptions): Promise<DocumentSession>;
}

/** 어댑터가 엔진 오류/런타임 예외를 하나의 보고 형식으로 바꾼 결과. */
export interface HeadlessFailure {
  ok: false;
  runtime: RuntimeKind;
  error: RuntimeErrorReport;
  /** 진단용 문맥(경로·함수 id 등). 성공 응답에는 없다. */
  context?: Record<string, string>;
}

export function runtimeError(
  code: RuntimeErrorCode,
  message: string,
  runtime: RuntimeKind,
  extras: { stage?: RuntimeErrorReport['stage']; engineCode?: ErrorCode; details?: Record<string, unknown> } = {},
): RuntimeErrorReport {
  const definition = runtimeErrorDefinition(code);
  return {
    code,
    stage: extras.stage ?? definition.stage,
    message,
    runtime,
    ...(extras.engineCode ? { engineCode: extras.engineCode } : {}),
    recoverable: definition.recoverable,
    documentUnchanged: definition.documentUnchanged,
    ...(extras.details ? { details: extras.details } : {}),
  };
}

/** 문서 요약 — 런타임이 달라도 같은 문서면 같은 값이어야 한다. */
export interface HeadlessDocumentView {
  format: DocumentFormat;
  documentId: string;
  revision: string;
  byteLength: number;
  parts: number;
  objects: number;
  validation: DocumentInventory['validation'];
  unsupported: DocumentInventory['unsupported'];
}
