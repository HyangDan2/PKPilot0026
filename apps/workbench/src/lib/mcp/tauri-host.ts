/**
 * Tauri IPC transport — 데스크톱 셸(Rust)의 `mcp_host_call` 명령과
 * `pkpilot-mcp-host-event` 이벤트를 `McpHostTransport` 표면으로 옮긴다.
 *
 * `@tauri-apps/api/*`는 동적 import로만 부른다 — 웹 번들은 이 파일을 실행하지 않는다.
 * Rust 쪽(`apps/desktop/src-tauri/src/mcp_host.rs`)은 호스트 sidecar(office-mcp-host) 프로세스를
 * 띄우고 JSON-line 요청/응답을 중계하며, 호스트가 보낸 이벤트(승인 요청 등)를 WebView로 emit한다.
 */

import type { McpHostTransport } from './host';

export const MCP_HOST_CALL_COMMAND = 'mcp_host_call';
export const MCP_HOST_EVENT_NAME = 'pkpilot-mcp-host-event';

export async function createTauriHostTransport(): Promise<McpHostTransport> {
  const [core, event] = await Promise.all([
    import('@tauri-apps/api/core'),
    import('@tauri-apps/api/event'),
  ]);

  const listeners = new Set<(payload: unknown) => void>();
  let unlisten: (() => void) | null = null;
  let listening: Promise<void> | null = null;

  const ensureListening = (): Promise<void> => {
    if (listening === null) {
      listening = event
        .listen<unknown>(MCP_HOST_EVENT_NAME, (message) => {
          for (const listener of listeners) listener(message.payload);
        })
        .then((off) => {
          unlisten = off;
        })
        .catch((cause: unknown) => {
          listening = null;
          throw cause;
        });
    }
    return listening;
  };

  return {
    async call(method: string, params: unknown): Promise<unknown> {
      return await core.invoke<unknown>(MCP_HOST_CALL_COMMAND, { method, params: params ?? null });
    },
    subscribe(listener: (payload: unknown) => void): () => void {
      listeners.add(listener);
      void ensureListening().catch(() => undefined);
      return () => {
        listeners.delete(listener);
        if (listeners.size === 0 && unlisten !== null) {
          const off = unlisten;
          unlisten = null;
          listening = null;
          off();
        }
      };
    },
  };
}
