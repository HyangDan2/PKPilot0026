/**
 * 실제 네이티브 호스트 브리지 구현 — WO-PK0026-R20-0001 P1-1.
 *
 * 데스크톱(Tauri)과 테스트 하네스가 **같은 브리지 코드**를 쓴다. 다른 것은 transport 하나뿐이다:
 *  - Tauri: `tauri-host.ts` — `invoke('mcp_host_call')` + `listen('pkpilot-mcp-host-event')`
 *  - 테스트 하네스: `window.__PKPILOT_MCP_HOST_TRANSPORT__`(Playwright RPC)
 *
 * 호스트 프로세스는 MCP 서버를 실제 child process(stdio MCP transport 또는 loopback HTTP)로
 * 띄우고, Office 모듈의 `approval` 훅이 보낸 승인 요청을 이벤트로 올려 보낸다. 브리지는
 * 그 요청/응답을 `OfficeMcpHostBridge` 계약 모양으로 옮기기만 한다 — 정책·엔진 로직 없음.
 */

import type {
  McpApprovalDecision,
  McpHostError,
  McpHostEvent,
  McpHostStatus,
  McpRegisterFileRequest,
  McpToolCallResult,
  OfficeMcpHostBridge,
} from './contract';
import type { McpHostTransport } from './host';

export const NATIVE_HOST_NAME = 'HD2Lab Office Desktop Host';
export const NATIVE_HOST_VERSION = '0.2.0-p1.1-candidate';

/** transport가 거절한 오류(호스트 오류 봉투)를 Error + 코드 필드로 정규화한다. */
export function toHostCallError(cause: unknown): Error & McpHostError {
  const record = (typeof cause === 'object' && cause !== null ? cause : {}) as Record<string, unknown>;
  const code = typeof record['code'] === 'string' && record['code'] !== '' ? record['code'] : 'HOST_ERROR';
  const message =
    typeof record['message'] === 'string' && record['message'] !== ''
      ? record['message']
      : cause instanceof Error
        ? cause.message
        : String(cause);
  const error = new Error(message) as Error & Record<string, unknown>;
  error.name = 'McpHostError';
  error['code'] = code;
  error.message = message;
  if (typeof record['recoverable'] === 'boolean') error['recoverable'] = record['recoverable'];
  if (typeof record['documentUnchanged'] === 'boolean') error['documentUnchanged'] = record['documentUnchanged'];
  if (record['details'] !== undefined) error['details'] = record['details'];
  return error as unknown as Error & McpHostError;
}

/** 호스트 오류 봉투에서 표시 부분만 뽑는다. */
export function hostErrorOf(cause: unknown): McpHostError {
  const normalized = toHostCallError(cause);
  const record = normalized as unknown as Record<string, unknown>;
  return {
    code: String(record['code'] ?? 'HOST_ERROR'),
    message: normalized.message,
    ...(typeof record['recoverable'] === 'boolean' ? { recoverable: record['recoverable'] } : {}),
    ...(typeof record['documentUnchanged'] === 'boolean'
      ? { documentUnchanged: record['documentUnchanged'] }
      : {}),
    ...(record['details'] === undefined ? {} : { details: record['details'] }),
  };
}

function asStatus(value: unknown): McpHostStatus {
  if (typeof value !== 'object' || value === null) {
    throw toHostCallError({ code: 'HOST_PROTOCOL_ERROR', message: '호스트가 상태 스냅샷을 돌려주지 않았습니다.' });
  }
  return value as McpHostStatus;
}

function isHostEvent(value: unknown): value is McpHostEvent {
  if (typeof value !== 'object' || value === null) return false;
  const type = (value as { type?: unknown }).type;
  return type === 'approval-request' || type === 'approval-resolved' || type === 'status';
}

/**
 * transport 하나로 `OfficeMcpHostBridge`를 만든다.
 * 이벤트 구독은 브리지 생성 시 한 번만 transport에 건다.
 */
export function createNativeHostBridge(transport: McpHostTransport): OfficeMcpHostBridge {
  const listeners = new Set<(event: McpHostEvent) => void>();

  transport.subscribe((raw) => {
    if (!isHostEvent(raw)) return;
    for (const listener of listeners) listener(raw);
  });

  const callStatus = async (method: string, params: unknown = null): Promise<McpHostStatus> => {
    try {
      return asStatus(await transport.call(method, params));
    } catch (cause) {
      throw toHostCallError(cause);
    }
  };

  return {
    kind: 'native',
    name: NATIVE_HOST_NAME,
    version: NATIVE_HOST_VERSION,

    status: () => callStatus('status'),
    registerModule: () => callStatus('registerModule', null),
    unregisterModule: () => callStatus('unregisterModule', null),
    start: () => callStatus('start', null),
    stop: () => callStatus('stop', null),
    connect: () => callStatus('connect', null),
    disconnect: () => callStatus('disconnect', null),
    reconnect: () => callStatus('reconnect', null),
    cancel: () => callStatus('cancel', null),

    addDocument: (request: McpRegisterFileRequest) => callStatus('addDocument', request),
    removeDocument: (fileId: string) => callStatus('removeDocument', { fileId }),

    async callTool(name: string, args: unknown): Promise<McpToolCallResult> {
      try {
        const value = await transport.call('callTool', { name, args });
        if (typeof value !== 'object' || value === null) {
          return {
            tool: name,
            ok: false,
            structuredContent: null,
            error: { code: 'HOST_PROTOCOL_ERROR', message: '호스트가 도구 호출 결과를 돌려주지 않았습니다.' },
          };
        }
        return value as McpToolCallResult;
      } catch (cause) {
        return { tool: name, ok: false, structuredContent: null, error: hostErrorOf(cause) };
      }
    },

    async respondApproval(requestId: string, decision: McpApprovalDecision): Promise<void> {
      try {
        await transport.call('respondApproval', { requestId, decision });
      } catch (cause) {
        throw toHostCallError(cause);
      }
    },

    subscribe(listener: (event: McpHostEvent) => void): () => void {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
  };
}
