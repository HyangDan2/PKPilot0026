/**
 * R2.0 P1-1 네이티브 호스트 프로토콜 — 호스트 sidecar 프로세스와 Tauri 셸(또는 테스트 하네스) 사이의
 * JSON-line RPC 타입. Workbench 쪽 계약(`apps/workbench/src/lib/mcp/contract.ts`)과 같은 모양이며,
 * 이 파일은 Node 쪽(types only)에서 쓴다.
 */

export type HostTransportKind = 'stdio' | 'http';

export type HostModuleState =
  | 'NOT_REGISTERED'
  | 'DISCOVERED'
  | 'VERIFIED'
  | 'INSTALLED'
  | 'ATTACHING'
  | 'ACTIVE'
  | 'DRAINING'
  | 'DETACHED'
  | 'FAILED'
  | 'REJECTED';

export type HostConnectionPhase =
  | 'disconnected'
  | 'connecting'
  | 'connected'
  | 'reconnecting'
  | 'cancelled'
  | 'error';

export interface McpHostErrorEnvelope {
  readonly code: string;
  readonly message: string;
  readonly recoverable?: boolean;
  readonly documentUnchanged?: boolean;
  readonly details?: unknown;
}

export interface HostDocumentState {
  readonly documentId: string;
  readonly revision: string;
  readonly dirty: boolean;
}

export interface HostFileView {
  readonly fileId: string;
  readonly fileName: string;
  readonly byteLength: number;
  readonly revision: string | null;
  readonly originalDigest: string | null;
  readonly workspaceId: string | null;
  readonly path: string | null;
  readonly mcpDocument: HostDocumentState | null;
}

export interface HostStatus {
  readonly host: { readonly name: string; readonly version: string };
  readonly module: {
    readonly moduleId: string;
    readonly name: string;
    readonly version: string;
    readonly state: HostModuleState;
    readonly toolCount: number;
    readonly registeredAt: string | null;
  };
  readonly connection: {
    readonly serverId: string;
    readonly state: HostConnectionPhase;
    readonly generation: number | null;
    readonly lastError: McpHostErrorEnvelope | null;
  };
  readonly files: readonly HostFileView[];
  readonly server: {
    readonly state: 'stopped' | 'starting' | 'running' | 'error';
    readonly pid: number | null;
    readonly transport: HostTransportKind;
    readonly lastError?: McpHostErrorEnvelope | null;
  };
}

export interface HostApprovalRequest {
  readonly requestId: string;
  readonly tool: string;
  readonly functionId: string | null;
  readonly effect: 'read' | 'validate' | 'mutation' | 'create' | 'delete' | 'session';
  readonly permission: 'allow' | 'ask' | 'deny';
  readonly documentId: string | null;
  readonly workspaceId: string | null;
  readonly path: string | null;
  readonly input: unknown;
  readonly requestedAt: string;
}

export type HostEvent =
  | { readonly type: 'approval-request'; readonly request: HostApprovalRequest }
  | { readonly type: 'approval-resolved'; readonly requestId: string; readonly decision: 'allow' | 'deny' }
  | { readonly type: 'status'; readonly status: HostStatus };

/** 호스트 프로세스 stdout 으로 나가는 줄 — 응답(id) 또는 이벤트(event). */
export type HostLine =
  | { readonly id: number | string; readonly result: unknown }
  | { readonly id: number | string; readonly error: McpHostErrorEnvelope }
  | { readonly event: string; readonly payload: unknown };

/** 호스트 프로세스 stdin 으로 들어오는 요청 줄. */
export interface HostRequestLine {
  readonly id: number | string;
  readonly method: string;
  readonly params?: unknown;
}

/** 자식 MCP 서버 프로세스(stdin/stdout 은 MCP, 제어 소켓은 승인·준비 알림)와 오가는 줄. */
export type ChildControlLine =
  | { readonly type: 'ready'; readonly url?: string; readonly port?: number; readonly transport: HostTransportKind; readonly tools?: number }
  | { readonly type: 'approval-request'; readonly requestId: string; readonly request: Record<string, unknown> }
  | { readonly type: 'approval-response'; readonly requestId: string; readonly decision: 'allow' | 'deny' }
  | { readonly type: 'log'; readonly message: string };

export const HOST_NAME = 'HD2Lab Office Desktop Host';
export const HOST_VERSION = '0.2.0-p1.1-candidate';
export const MODULE_ID = 'office';
export const MODULE_NAME = 'Office Standalone';
export const MODULE_VERSION = '2.0.0';
export const SERVER_ID = 'office-standalone';
