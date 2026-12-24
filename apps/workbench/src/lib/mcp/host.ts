/**
 * 네이티브 호스트 브리지 감지 — WO-PK0026-R20-0001-REV00 B 범위 "Native host만 파일 접근
 * 권한에 따라 파일 등록, 브라우저 단독에서 임의 shell/server 접근 금지"의 경계다.
 *
 * 데스크톱 셸(또는 승인된 네이티브 호스트)이 `window.__PKPILOT_MCP_HOST__`에
 * `OfficeMcpHostBridge`를 주입하면 그 객체만 쓴다. 브라우저 단독 정적 빌드에는 이 전역이
 * 없으므로 `detectMcpHostBridge()`가 `null`을 돌려주고, 패널은 "네이티브 호스트 전용" 안내만
 * 보여 준다 — 셸 실행·로컬 서버 탐색·임의 포트 접속 같은 시도는 코드에 없다.
 */

import type { OfficeMcpHostBridge } from './contract';

export const MCP_HOST_GLOBAL_KEY = '__PKPILOT_MCP_HOST__';

const REQUIRED_METHODS = [
  'status',
  'registerModule',
  'unregisterModule',
  'connect',
  'reconnect',
  'cancel',
  'registerFile',
] as const;

function isHostBridge(candidate: unknown): candidate is OfficeMcpHostBridge {
  if (typeof candidate !== 'object' || candidate === null) return false;
  const record = candidate as Record<string, unknown>;
  if (record['kind'] !== 'native') return false;
  if (typeof record['name'] !== 'string' || typeof record['version'] !== 'string') return false;
  return REQUIRED_METHODS.every((method) => typeof record[method] === 'function');
}

/** 주입된 네이티브 호스트 브리지 — 없으면 `null`(브라우저 단독 실행). */
export function detectMcpHostBridge(): OfficeMcpHostBridge | null {
  if (typeof window === 'undefined') return null;
  const candidate = (window as unknown as Record<string, unknown>)[MCP_HOST_GLOBAL_KEY];
  return isHostBridge(candidate) ? candidate : null;
}
