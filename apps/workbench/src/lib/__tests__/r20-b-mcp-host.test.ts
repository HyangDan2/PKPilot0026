import { afterEach, describe, expect, it } from 'vitest';

import type { OfficeMcpHostBridge } from '../mcp/contract';
import { MCP_HOST_GLOBAL_KEY, detectMcpHostBridge } from '../mcp/host';

/** 브리지 모양을 갖춘 최소 객체(실행은 하지 않음). */
function validBridge(): OfficeMcpHostBridge {
  const reject = (): Promise<never> => Promise.reject(new Error('not used in this test'));
  return {
    kind: 'native',
    name: 'Test Host',
    version: '1.0.0',
    status: reject,
    registerModule: reject,
    unregisterModule: reject,
    start: reject,
    stop: reject,
    connect: reject,
    disconnect: reject,
    reconnect: reject,
    cancel: reject,
    addDocument: reject,
    removeDocument: reject,
    callTool: reject,
    respondApproval: () => Promise.resolve(),
    subscribe: () => () => undefined,
  };
}

const globalRecord = globalThis as unknown as { window?: Record<string, unknown> };

afterEach(() => {
  delete globalRecord.window;
});

describe('R2.0 B — 네이티브 호스트 브리지 감지 (브라우저 단독 경계)', () => {
  it('window가 없으면(SSR·Node) null — 호스트 없음', () => {
    expect(detectMcpHostBridge()).toBeNull();
  });

  it('브라우저 단독(window만 있고 주입 없음)이면 null', () => {
    globalRecord.window = {};
    expect(detectMcpHostBridge()).toBeNull();
  });

  it('모양이 어긋난 주입은 무시한다 — kind가 native가 아니거나 메서드가 빠짐', () => {
    const partial = { ...validBridge(), addDocument: undefined };
    globalRecord.window = { [MCP_HOST_GLOBAL_KEY]: partial };
    expect(detectMcpHostBridge()).toBeNull();

    globalRecord.window = { [MCP_HOST_GLOBAL_KEY]: { ...validBridge(), kind: 'browser' } };
    expect(detectMcpHostBridge()).toBeNull();

    globalRecord.window = { [MCP_HOST_GLOBAL_KEY]: 'not-an-object' };
    expect(detectMcpHostBridge()).toBeNull();
  });

  it('유효한 네이티브 호스트 브리지는 그 객체를 그대로 돌려준다', () => {
    const bridge = validBridge();
    globalRecord.window = { [MCP_HOST_GLOBAL_KEY]: bridge };
    expect(detectMcpHostBridge()).toBe(bridge);
  });
});
