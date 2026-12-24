/**
 * 네이티브 호스트 브리지 감지 — WO-PK0026-R20-0001-REV00 B 범위 "Native host만 파일 접근
 * 권한에 따라 파일 등록, 브라우저 단독에서 임의 shell/server 접근 금지"의 경계다.
 *
 * 데스크톱 셸(또는 승인된 네이티브 호스트)이 `window.__PKPILOT_MCP_HOST__`에
 * `OfficeMcpHostBridge`를 주입하면 그 객체만 쓴다. 브라우저 단독 정적 빌드에는 이 전역이
 * 없으므로 `detectMcpHostBridge()`가 `null`을 돌려주고, 패널은 "네이티브 호스트 전용" 안내만
 * 보여 준다 — 셸 실행·로컬 서버 탐색·임의 포트 접속 같은 시도는 코드에 없다.
 *
 * R2.0 P1-1(Draft PR 후속): 실제 Desktop(Tauri) 호스트 제공자는 두 경로 중 하나로 만든다.
 *  1) Tauri 런타임(`isTauriRuntime()`) — `lib/mcp/tauri-host.ts`가 `invoke('mcp_host_call')`와
 *     `listen('pkpilot-mcp-host-event')`로 실제 호스트 sidecar 프로세스와 통신하는 transport를 만들고
 *     `lib/mcp/native-bridge.ts`의 같은 브리지 구현으로 감싼다.
 *  2) 테스트 하네스 — `window.__PKPILOT_MCP_HOST_TRANSPORT__`(call/subscribe)가 주입되면 같은
 *     브리지 구현을 그 transport로 감싼다(Playwright E2E가 정적 UI → 실제 host → 실제 MCP
 *     child process 경로를 그대로 검증할 때 쓴다).
 * 어느 쪽도 없으면 `resolveMcpHostBridge()`는 null — 브라우저 단독 가드가 유지된다.
 */

import type { OfficeMcpHostBridge } from './contract';
import { isTauriRuntime } from '../platform/file-access';

export const MCP_HOST_GLOBAL_KEY = '__PKPILOT_MCP_HOST__';
/** 네이티브 transport 주입 지점(Tauri IPC 또는 테스트 하네스) — 브리지 구현은 항상 `native-bridge.ts` 하나다. */
export const MCP_HOST_TRANSPORT_KEY = '__PKPILOT_MCP_HOST_TRANSPORT__';

/** 호스트 프로세스와 오가는 최소 transport 표면(요청 → 응답, 이벤트 구독). */
export interface McpHostTransport {
  call(method: string, params: unknown): Promise<unknown>;
  subscribe(listener: (event: unknown) => void): () => void;
}

const REQUIRED_METHODS = [
  'status',
  'registerModule',
  'unregisterModule',
  'start',
  'stop',
  'connect',
  'disconnect',
  'reconnect',
  'cancel',
  'addDocument',
  'removeDocument',
  'callTool',
  'respondApproval',
  'subscribe',
] as const;

function isHostBridge(candidate: unknown): candidate is OfficeMcpHostBridge {
  if (typeof candidate !== 'object' || candidate === null) return false;
  const record = candidate as Record<string, unknown>;
  if (record['kind'] !== 'native') return false;
  if (typeof record['name'] !== 'string' || typeof record['version'] !== 'string') return false;
  return REQUIRED_METHODS.every((method) => typeof record[method] === 'function');
}

function isHostTransport(candidate: unknown): candidate is McpHostTransport {
  if (typeof candidate !== 'object' || candidate === null) return false;
  const record = candidate as Record<string, unknown>;
  return typeof record['call'] === 'function' && typeof record['subscribe'] === 'function';
}

/** 주입된 네이티브 호스트 브리지 — 없으면 `null`(브라우저 단독 실행). */
export function detectMcpHostBridge(): OfficeMcpHostBridge | null {
  if (typeof window === 'undefined') return null;
  const candidate = (window as unknown as Record<string, unknown>)[MCP_HOST_GLOBAL_KEY];
  return isHostBridge(candidate) ? candidate : null;
}

/** 주입된 호스트 transport(Tauri transport 또는 테스트 하네스) — 없으면 `null`. */
export function detectHostTransport(): McpHostTransport | null {
  if (typeof window === 'undefined') return null;
  const candidate = (window as unknown as Record<string, unknown>)[MCP_HOST_TRANSPORT_KEY];
  return isHostTransport(candidate) ? candidate : null;
}

/**
 * 비동기 호스트 브리지 해석 — 패널이 열릴 때 한 번 부른다.
 *  1. 이미 주입된 `window.__PKPILOT_MCP_HOST__`(테스트 더블 포함)가 유효하면 그대로.
 *  2. `window.__PKPILOT_MCP_HOST_TRANSPORT__`가 있으면 실제 브리지 구현으로 감싼다(하네스).
 *  3. Tauri 런타임이면 Tauri IPC transport를 실제 브리지 구현으로 감싼다(데스크톱).
 *  4. 어느 것도 없으면 null — 브라우저 단독 가드(`NATIVE_HOST_REQUIRED`) 유지.
 *
 * 브라우저 단독 빌드에서는 어떤 분기도 실행되지 않는다(동적 import 전에 null 반환).
 */
export async function resolveMcpHostBridge(): Promise<OfficeMcpHostBridge | null> {
  const injected = detectMcpHostBridge();
  if (injected !== null) return injected;
  if (typeof window === 'undefined') return null;

  const record = window as unknown as Record<string, unknown>;
  const transport = detectHostTransport();
  if (transport !== null) {
    const { createNativeHostBridge } = await import('./native-bridge');
    const bridge = createNativeHostBridge(transport);
    record[MCP_HOST_GLOBAL_KEY] = bridge;
    return bridge;
  }

  if (!isTauriRuntime()) return null;

  try {
    const [{ createNativeHostBridge }, { createTauriHostTransport }] = await Promise.all([
      import('./native-bridge'),
      import('./tauri-host'),
    ]);
    const tauriTransport = await createTauriHostTransport();
    const bridge = createNativeHostBridge(tauriTransport);
    record[MCP_HOST_GLOBAL_KEY] = bridge;
    return bridge;
  } catch {
    // Tauri IPC를 열지 못하면 호스트 없음으로 폴백한다(브라우저 단독과 같은 안내).
    return null;
  }
}
