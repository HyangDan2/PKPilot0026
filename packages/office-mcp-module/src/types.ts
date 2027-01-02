/**
 * R2.0 Office MCP Module — 공개 타입.
 *
 * 이 파일의 `OfficeMcpModule` / `OfficeToolDefinition` / `OfficeExecutionContext` /
 * `OfficeToolResult`는 frozen `MCPilot0001` Module SDK(`@mcpilot/sdk@0.1.0-alpha`,
 * `McpModule`·`ToolDefinition`·`ExecutionContext`·`ToolResult`)와 **구조 호환**이다.
 *
 * - `defineModule`/`defineTool`은 아이덴티티 함수이므로 런타임 의존성이 필요 없다.
 * - 공개 저장소(PKPilot0026)는 비공개 `@mcpilot/sdk` 패키지에 의존하지 않고, 같은 이름·
 *   같은 타입 계약만 구조적으로 선언한다. 호환성은 `MCPilot0001`의 실제 Core Runtime·
 *   SchemaStore·Transport로 E2E 검증한다(문서 `docs/engineering-a/wo-r20-a/COMPATIBILITY.md`).
 */

import type { JsonSchema } from '@pkpilot0026/contracts';

/* ------------------------------------------------------------------------- */
/* MCPilot0001 Module SDK 호환 표면                                            */
/* ------------------------------------------------------------------------- */

/** `@mcpilot/sdk` `ToolAnnotations`와 같은 필드. */
export interface OfficeToolAnnotations {
  title?: string;
  readOnlyHint?: boolean;
  destructiveHint?: boolean;
  idempotentHint?: boolean;
  openWorldHint?: boolean;
}

/** `@mcpilot/sdk` `ContentBlock`과 같은 모양. */
export type OfficeContentBlock =
  | { type: 'text'; text: string }
  | { type: 'image'; data: string; mimeType: string }
  | { type: 'audio'; data: string; mimeType: string }
  | { type: 'resource'; resource: Record<string, unknown> }
  | { type: 'resource_link'; uri: string; name: string; [key: string]: unknown };

/** `@mcpilot/sdk` `ToolResult`와 같은 모양. */
export interface OfficeToolResult<Output = Record<string, unknown>> {
  content?: OfficeContentBlock[];
  structuredContent?: Output;
  isError?: boolean;
}

/** `@mcpilot/sdk` `ScopedLogger`와 같은 모양. */
export interface OfficeLogger {
  debug(message: string, fields?: Record<string, unknown>): void;
  info(message: string, fields?: Record<string, unknown>): void;
  warn(message: string, fields?: Record<string, unknown>): void;
  error(message: string, fields?: Record<string, unknown>): void;
}

/** `@mcpilot/sdk` `ExecutionLimitsView`와 같은 모양. */
export interface OfficeRuntimeLimitsView {
  readonly maxPayloadBytes: number;
  readonly defaultToolTimeoutMs: number;
  readonly sessionIdleTimeoutMs: number;
  readonly logBufferCapacity: number;
}

/** `@mcpilot/sdk` `ModuleContext`와 같은 모양. */
export interface OfficeModuleContext {
  moduleId: string;
  logger: OfficeLogger;
  config: OfficeRuntimeLimitsView;
  signal: AbortSignal;
}

/** `@mcpilot/sdk` `ExecutionContext`와 같은 모양(핸들러가 쓰는 필드). */
export interface OfficeExecutionContext {
  requestId: string;
  jsonRpcId: string | number | null;
  sessionId?: string;
  transport: 'stdio' | 'http';
  protocolVersion?: string;
  clientInfo?: { name: string; version: string };
  moduleId: string;
  toolName: string;
  signal: AbortSignal;
  deadlineEpochMs: number;
  logger: OfficeLogger;
  state: Map<string, unknown>;
  /** 세션 스코프 저장소. 열어 둔 문서는 이 객체에 바인딩된다. */
  session: Map<string, unknown>;
}

/** `@mcpilot/sdk` `ToolDefinition`과 같은 모양. */
export interface OfficeToolDefinition<
  Input = Record<string, unknown>,
  Output = Record<string, unknown>,
> {
  name: string;
  title?: string;
  description: string;
  inputSchema: JsonSchema;
  outputSchema?: JsonSchema;
  annotations?: OfficeToolAnnotations;
  timeoutMs?: number;
  handler(
    input: Input,
    ctx: OfficeExecutionContext,
  ): Promise<OfficeToolResult<Output>> | OfficeToolResult<Output>;
}

/** `@mcpilot/sdk` `McpModule`과 같은 모양 — `MCPilot0001` Runtime에 그대로 등록된다. */
export interface OfficeMcpModule {
  id: string;
  name: string;
  version: string;
  tools: readonly OfficeToolDefinition[];
  init?(ctx: OfficeModuleContext): void | Promise<void>;
  dispose?(): void | Promise<void>;
}

/* ------------------------------------------------------------------------- */
/* Office Module 계약                                                         */
/* ------------------------------------------------------------------------- */

/** 도구의 효과 분류 — 단일 정본은 `registry.ts`의 `classifyEngineEffect`. */
export type OfficeEffect = 'read' | 'validate' | 'mutation' | 'create' | 'delete' | 'session';

/** 기본 권한 정책: 조회·검증 allow, mutation·create ask, 삭제 deny. */
export type OfficePermission = 'allow' | 'ask' | 'deny';

/** 호스트가 명시적으로 등록하는 허용 workspace 루트. */
export interface OfficeWorkspaceDefinition {
  /** 도구 인자에서 workspace를 지목하는 짧은 식별자. */
  readonly id: string;
  /** 허용 루트의 절대 경로. 이 디렉터리 밖으로는 어떤 경로도 해석하지 않는다. */
  readonly root: string;
}

/** host 승인 훅에 전달되는 요청 — 무엇을 왜 묻는지 그대로 담는다. */
export interface OfficeApprovalRequest {
  readonly tool: string;
  readonly functionId: string | null;
  readonly effect: OfficeEffect;
  readonly permission: OfficePermission;
  readonly documentId: string | null;
  readonly workspaceId?: string;
  readonly path?: string;
  readonly input: unknown;
}

/** host 승인 훅. `true`만이 승인이다(예외·거짓은 모두 거부). */
export type OfficeApprovalHandler = (request: OfficeApprovalRequest) => boolean | Promise<boolean>;

export interface OfficeModuleOptions {
  /** 명시적으로 허용하는 workspace 목록. 비어 있으면 모든 파일 도구가 거부된다. */
  readonly workspaces: readonly OfficeWorkspaceDefinition[];
  /** `ask` 권한 도구의 실행 전 host 승인 훅. 없으면 `ask` 도구는 항상 거부된다. */
  readonly approval?: OfficeApprovalHandler;
  /**
   * host가 소유하는 권한 재정의(도구 이름 → allow|ask|deny).
   * 기본 정책을 넓히는 것도 host 선택이며, 모듈이 MCP 인자로 권한을 바꾸지는 않는다.
   */
  readonly permissions?: Readonly<Record<string, OfficePermission>>;
  readonly moduleId?: string;
  readonly moduleName?: string;
  readonly moduleVersion?: string;
  /** 한 문서 파일의 최대 바이트(기본 64 MiB). 초과 시 `LIMIT_EXCEEDED`. */
  readonly maxDocumentBytes?: number;
}

/** 열린 문서의 공개 요약 — 도구 결과에 실린다. */
export interface OfficeDocumentInfo {
  readonly documentId: string;
  readonly fileRef: string;
  readonly workspaceId: string;
  readonly path: string;
  readonly format: 'pptx' | 'docx' | 'xlsx';
  readonly revision: string;
  readonly originalDigest: string;
  readonly savedDigest: string;
  readonly byteLength: number;
  readonly dirty: boolean;
}

export interface OfficeDocumentValidation {
  readonly ok: boolean;
  readonly errors: string[];
  readonly warnings: string[];
}

export interface OfficeDocumentListEntry {
  readonly documentId: string;
  readonly fileRef: string;
  readonly workspaceId: string;
  readonly path: string;
  readonly format: 'pptx' | 'docx' | 'xlsx';
  readonly revision: string;
  readonly dirty: boolean;
}
