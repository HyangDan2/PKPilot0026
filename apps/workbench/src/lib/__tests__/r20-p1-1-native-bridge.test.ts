import { describe, expect, it, vi } from 'vitest';

import {
  MCP_ERROR_HINTS,
  describeMcpError,
  describeMcpErrorDetails,
  type McpApprovalRequest,
  type McpHostEvent,
  type McpHostStatus,
  type McpToolCallResult,
  type OfficeMcpHostBridge,
} from '../mcp/contract';
import { createNativeHostBridge, hostErrorOf, toHostCallError } from '../mcp/native-bridge';
import type { McpHostTransport } from '../mcp/host';
import { McpIntegrationController, createMemoryPreferenceStore } from '../mcp/controller';

const baseStatus: McpHostStatus = {
  host: { name: 'HD2Lab Office Desktop Host', version: '0.2.0-p1.1-candidate' },
  module: {
    moduleId: 'office',
    name: 'Office Standalone',
    version: '2.0.0',
    state: 'NOT_REGISTERED',
    toolCount: 0,
    registeredAt: null,
  },
  connection: { serverId: 'office-standalone', state: 'disconnected', generation: null, lastError: null },
  files: [],
  server: { state: 'stopped', pid: null, transport: 'stdio' },
};

function createFakeTransport() {
  const calls: Array<{ method: string; params: unknown }> = [];
  const listeners = new Set<(event: unknown) => void>();
  const transport: McpHostTransport = {
    async call(method, params) {
      calls.push({ method, params });
      if (method === 'callTool') {
        return { tool: (params as { name: string }).name, ok: true, structuredContent: { ok: true }, error: null };
      }
      if (method === 'respondApproval') return { ok: true };
      return baseStatus;
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
  };
  return {
    transport,
    calls,
    emit(event: unknown) {
      for (const listener of listeners) listener(event);
    },
  };
}

describe('R2.0 P1-1 — 네이티브 브리지 구현 (transport → OfficeMcpHostBridge)', () => {
  it('모든 브리지 메서드가 호스트 RPC 이름·인자로 그대로 흐른다', async () => {
    const fake = createFakeTransport();
    const bridge = createNativeHostBridge(fake.transport);
    expect(bridge.kind).toBe('native');

    await bridge.status();
    await bridge.registerModule();
    await bridge.unregisterModule();
    await bridge.start();
    await bridge.stop();
    await bridge.connect();
    await bridge.disconnect();
    await bridge.reconnect();
    await bridge.cancel();
    await bridge.addDocument({
      documentId: 'doc:1',
      fileName: 'sample.xlsx',
      byteLength: 10,
      revision: 'sha256:aaaaaaaaaaaa:10',
      originalDigest: 'sha256:bbbb',
    });
    await bridge.removeDocument('file:1');
    const toolResult = await bridge.callTool('xlsx_cell_set', { documentId: 'mcp:1' });
    expect(toolResult).toMatchObject({ tool: 'xlsx_cell_set', ok: true });
    await bridge.respondApproval('ap-1', 'allow');

    expect(fake.calls.map((call) => call.method)).toEqual([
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
    ]);
    expect(fake.calls[9]?.params).toMatchObject({ fileName: 'sample.xlsx', originalDigest: 'sha256:bbbb' });
    expect(fake.calls[10]?.params).toEqual({ fileId: 'file:1' });
    expect(fake.calls[11]?.params).toEqual({ name: 'xlsx_cell_set', args: { documentId: 'mcp:1' } });
    expect(fake.calls[12]?.params).toEqual({ requestId: 'ap-1', decision: 'allow' });
  });

  it('호스트 오류 봉투를 코드 있는 Error 로 정규화한다', async () => {
    const transport: McpHostTransport = {
      call: async () => {
        throw { code: 'NATIVE_HOST_UNAVAILABLE', message: '호스트 sidecar 없음', recoverable: true, documentUnchanged: true };
      },
      subscribe: () => () => undefined,
    };
    const bridge = createNativeHostBridge(transport);
    await expect(bridge.status()).rejects.toMatchObject({
      code: 'NATIVE_HOST_UNAVAILABLE',
      message: '호스트 sidecar 없음',
      recoverable: true,
      documentUnchanged: true,
    });
    // callTool 은 던지지 않고 오류 결과로 돌려준다 — UI가 코드를 그대로 표시한다.
    const result = await bridge.callTool('xlsx_cell_set', {});
    expect(result.ok).toBe(false);
    expect(result.error).toMatchObject({ code: 'NATIVE_HOST_UNAVAILABLE', message: '호스트 sidecar 없음' });
    expect(hostErrorOf({ code: 'FILE_EXISTS', message: 'exists' })).toEqual({
      code: 'FILE_EXISTS',
      message: 'exists',
    });
    expect(toHostCallError(new Error('boom'))).toMatchObject({ code: 'HOST_ERROR', message: 'boom' });
  });

  it('호스트 이벤트(승인 요청·결정)를 구독자에게 전달하고, 모양이 틀린 이벤트는 버린다', () => {
    const fake = createFakeTransport();
    const bridge = createNativeHostBridge(fake.transport);
    const received: McpHostEvent[] = [];
    const unsubscribe = bridge.subscribe((event) => received.push(event));

    const request: McpApprovalRequest = {
      requestId: 'ap-9',
      tool: 'xlsx_cell_set',
      functionId: 'xlsx.cell.set',
      effect: 'mutation',
      permission: 'ask',
      documentId: 'mcp:file:1:1',
      workspaceId: 'doc1',
      path: 'sample.xlsx',
      input: { sheet: '요약' },
      requestedAt: '2026-12-24T00:00:00.000Z',
    };
    fake.emit({ type: 'approval-request', request });
    fake.emit({ type: 'approval-resolved', requestId: 'ap-9', decision: 'allow' });
    fake.emit({ type: 'unknown-event' });
    fake.emit(null);
    expect(received.map((event) => event.type)).toEqual(['approval-request', 'approval-resolved']);

    unsubscribe();
    fake.emit({ type: 'approval-resolved', requestId: 'ap-9', decision: 'deny' });
    expect(received).toHaveLength(2);
  });

  it('오류 코드별 안내 문구는 코드 원문을 포함한다 (FILE_EXISTS · EXTERNAL_MODIFICATION · STALE_REVISION · SAVE_FAILED)', () => {
    for (const code of ['FILE_EXISTS', 'EXTERNAL_MODIFICATION', 'STALE_REVISION', 'SAVE_FAILED']) {
      expect(MCP_ERROR_HINTS[code]).toBeDefined();
      const text = describeMcpError({ code, message: 'detail' });
      expect(text).toContain(code);
      expect(text).toContain(MCP_ERROR_HINTS[code]!);
    }
  });

  it('A PR #90 오류 코드 4종의 details 스키마를 UI 표시 한줄로 옮긴다', () => {
    expect(
      describeMcpErrorDetails({
        code: 'EXTERNAL_MODIFICATION',
        message: 'changed',
        recoverable: false,
        documentUnchanged: true,
        details: { documentId: 'mcp-1', expectedDigest: 'sha256:aaaa', actualDigest: 'sha256:bbbb' },
      }),
    ).toBe('documentId=mcp-1 · expectedDigest=sha256:aaaa · actualDigest=sha256:bbbb');
    expect(
      describeMcpErrorDetails({
        code: 'STALE_REVISION',
        message: 'stale',
        recoverable: true,
        details: { documentId: 'mcp-1', expectedRevision: 'sha256:1:10', currentRevision: 'sha256:2:10' },
      }),
    ).toBe('documentId=mcp-1 · expectedRevision=sha256:1:10 · currentRevision=sha256:2:10');
    expect(
      describeMcpErrorDetails({ code: 'SAVE_FAILED', message: 'locked', details: { reason: 'lock-timeout' } }),
    ).toBe('reason=lock-timeout');
    expect(describeMcpErrorDetails({ code: 'FILE_EXISTS', message: 'exists' })).toBeNull();
    expect(
      hostErrorOf({
        code: 'EXTERNAL_MODIFICATION',
        message: 'changed',
        recoverable: false,
        documentUnchanged: true,
        details: { expectedDigest: 'a', actualDigest: 'b' },
      }),
    ).toMatchObject({
      code: 'EXTERNAL_MODIFICATION',
      recoverable: false,
      documentUnchanged: true,
      details: { expectedDigest: 'a', actualDigest: 'b' },
    });
  });
});

/* ------------------------------------------------------------------------- */
/* 컨트롤러 — 승인 UI 흐름 · 취소 · 도구 호출                                  */
/* ------------------------------------------------------------------------- */

class HostDouble implements OfficeMcpHostBridge {
  readonly kind = 'native' as const;
  name = 'HD2Lab Office Desktop Host';
  version = '0.2.0-test';
  readonly calls: string[] = [];
  readonly listeners = new Set<(event: McpHostEvent) => void>();
  statusValue: McpHostStatus = {
    ...baseStatus,
    module: { ...baseStatus.module, state: 'ACTIVE', toolCount: 124 },
    connection: { serverId: 'office-standalone', state: 'connected', generation: 1, lastError: null },
    files: [
      {
        fileId: 'file:1',
        fileName: 'sample.xlsx',
        byteLength: 5282,
        revision: 'sha256:aaaa:5282',
        originalDigest: 'sha256:bbbb',
        workspaceId: 'doc1',
        path: 'sample.xlsx',
        mcpDocument: { documentId: 'mcp:file:1:1', revision: 'sha256:aaaa:5282', dirty: false },
      },
    ],
  };
  pendingTool: ((result: McpToolCallResult) => void) | null = null;

  async status(): Promise<McpHostStatus> {
    this.calls.push('status');
    return this.statusValue;
  }
  async registerModule(): Promise<McpHostStatus> {
    this.calls.push('registerModule');
    return this.statusValue;
  }
  async unregisterModule(): Promise<McpHostStatus> {
    this.calls.push('unregisterModule');
    return this.statusValue;
  }
  async start(): Promise<McpHostStatus> {
    this.calls.push('start');
    return this.statusValue;
  }
  async stop(): Promise<McpHostStatus> {
    this.calls.push('stop');
    return this.statusValue;
  }
  async connect(): Promise<McpHostStatus> {
    this.calls.push('connect');
    return this.statusValue;
  }
  async disconnect(): Promise<McpHostStatus> {
    this.calls.push('disconnect');
    return this.statusValue;
  }
  async reconnect(): Promise<McpHostStatus> {
    this.calls.push('reconnect');
    return this.statusValue;
  }
  async cancel(): Promise<McpHostStatus> {
    this.calls.push('cancel');
    return this.statusValue;
  }
  async addDocument(): Promise<McpHostStatus> {
    this.calls.push('addDocument');
    return this.statusValue;
  }
  async removeDocument(): Promise<McpHostStatus> {
    this.calls.push('removeDocument');
    return this.statusValue;
  }
  callTool(name: string, args: unknown): Promise<McpToolCallResult> {
    this.calls.push(`callTool:${name}`);
    void args;
    return new Promise<McpToolCallResult>((resolve) => {
      this.pendingTool = resolve;
    });
  }
  async respondApproval(requestId: string, decision: 'allow' | 'deny'): Promise<void> {
    this.calls.push(`respondApproval:${requestId}:${decision}`);
    for (const listener of this.listeners) listener({ type: 'approval-resolved', requestId, decision });
  }
  subscribe(listener: (event: McpHostEvent) => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }
  emit(event: McpHostEvent): void {
    for (const listener of this.listeners) listener(event);
  }
}

describe('R2.0 P1-1 — 컨트롤러 승인·호출·취소 흐름', () => {
  const flush = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));

  it('도구 호출이 ask 승인 요청을 올리면 대기 목록에 넣고, 결정을 호스트로 되돌린다', async () => {
    const host = new HostDouble();
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    await controller.refresh();
    const pending = controller.callTool('xlsx_cell_set', { documentId: 'mcp:file:1:1' });
    expect(controller.getState().busy).toBe('calling-tool');

    const request: McpApprovalRequest = {
      requestId: 'ap-1',
      tool: 'xlsx_cell_set',
      functionId: 'xlsx.cell.set',
      effect: 'mutation',
      permission: 'ask',
      documentId: 'mcp:file:1:1',
      workspaceId: 'doc1',
      path: 'sample.xlsx',
      input: { sheet: '요약' },
      requestedAt: '2026-12-24T00:00:00.000Z',
    };
    host.emit({ type: 'approval-request', request });
    expect(controller.getState().pendingApprovals).toHaveLength(1);
    expect(controller.getState().feedback?.text).toContain('호스트 승인 요청');

    await controller.decideApproval('allow');
    expect(host.calls).toContain('respondApproval:ap-1:allow');
    expect(controller.getState().pendingApprovals).toHaveLength(0);

    host.pendingTool?.({
      tool: 'xlsx_cell_set',
      ok: true,
      structuredContent: { ok: true, meta: { revisionAfter: 'sha256:cccc:5300' } },
      error: null,
    });
    const result = await pending;
    expect(result?.ok).toBe(true);
    expect(controller.getState().lastToolResult?.ok).toBe(true);
    expect(controller.getState().feedback).toMatchObject({ kind: 'ok' });
    expect(controller.getState().feedback?.text).toContain('sha256:cccc:5300');
    expect(controller.getState().busy).toBe('idle');
  });

  it('승인 거절·도구 오류 코드는 상태와 피드백에 그대로 남는다', async () => {
    const host = new HostDouble();
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    await controller.refresh();
    const pending = controller.callTool('office_document_save', { documentId: 'mcp:file:1:1' });
    host.emit({
      type: 'approval-request',
      request: {
        requestId: 'ap-2',
        tool: 'office_document_save',
        functionId: null,
        effect: 'mutation',
        permission: 'ask',
        documentId: 'mcp:file:1:1',
        workspaceId: null,
        path: null,
        input: {},
        requestedAt: '2026-12-24T00:00:00.000Z',
      },
    });
    await controller.decideApproval('deny');
    host.pendingTool?.({
      tool: 'office_document_save',
      ok: false,
      structuredContent: null,
      error: { code: 'APPROVAL_REQUIRED', message: 'Host approval was not granted' },
    });
    await pending;
    expect(controller.getState().lastToolResult).toMatchObject({ ok: false });
    expect(controller.getState().feedback).toMatchObject({ kind: 'error', code: 'APPROVAL_REQUIRED' });
    expect(controller.getState().feedback?.text).toContain('APPROVAL_REQUIRED');
  });

  it('도구 호출 중 취소하면 호스트 cancel 이 불리고 대기 승인이 비워진다', async () => {
    const host = new HostDouble();
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    await controller.refresh();
    const pending = controller.callTool('xlsx_cell_set', {});
    host.emit({
      type: 'approval-request',
      request: {
        requestId: 'ap-3',
        tool: 'xlsx_cell_set',
        functionId: 'xlsx.cell.set',
        effect: 'mutation',
        permission: 'ask',
        documentId: 'mcp:file:1:1',
        workspaceId: 'doc1',
        path: 'sample.xlsx',
        input: {},
        requestedAt: '2026-12-24T00:00:00.000Z',
      },
    });
    expect(controller.getState().pendingApprovals).toHaveLength(1);
    await controller.cancel();
    expect(host.calls).toContain('cancel');
    expect(controller.getState().pendingApprovals).toHaveLength(0);
    expect(controller.getState().feedback?.text).toContain('취소');

    host.pendingTool?.({
      tool: 'xlsx_cell_set',
      ok: false,
      structuredContent: null,
      error: { code: 'TOOL_CANCELLED', message: '취소됨', documentUnchanged: true },
    });
    await pending;
    expect(controller.getState().lastToolResult?.error?.code).toBe('TOOL_CANCELLED');
    expect(controller.getState().busy).toBe('idle');
  });

  it('모듈 기동·정지·연결 해제·허용 파일 해제·문서 바로가기가 브리지 메서드로 흐른다', async () => {
    const host = new HostDouble();
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    await controller.refresh();
    host.calls.length = 0;
    await controller.stopModule();
    await controller.startModule();
    await controller.disconnect();
    await controller.removeDocument('file:1');

    const opened = controller.openDocument('file:1');
    host.pendingTool?.({
      tool: 'office_document_open',
      ok: true,
      structuredContent: { ok: true, document: { documentId: 'mcp:file:1:1', revision: 'sha256:aaaa:5282' } },
      error: null,
    });
    await opened;

    const saved = controller.saveDocument('file:1');
    host.pendingTool?.({
      tool: 'office_document_save',
      ok: true,
      structuredContent: { ok: true, saved: { documentId: 'mcp:file:1:1', revision: 'sha256:dddd:5400' } },
      error: null,
    });
    await saved;

    const reopened = controller.reopenDocument('file:1');
    await flush();
    host.pendingTool?.({
      tool: 'office_document_close',
      ok: true,
      structuredContent: { ok: true, documentId: 'mcp:file:1:1', closed: true },
      error: null,
    });
    await flush();
    host.pendingTool?.({
      tool: 'office_document_open',
      ok: true,
      structuredContent: { ok: true, document: { documentId: 'mcp:file:1:2', revision: 'sha256:dddd:5400' } },
      error: null,
    });
    await reopened;

    const called = host.calls.filter((call) => !call.startsWith('respondApproval') && call !== 'status');
    expect(called).toEqual([
      'stop',
      'start',
      'disconnect',
      'removeDocument',
      'callTool:office_document_open',
      'callTool:office_document_save',
      'callTool:office_document_close',
      'callTool:office_document_open',
    ]);
  });
});

describe('R2.0 P1-1 — Tauri IPC transport 어댑터', () => {
  it('invoke(mcp_host_call) 와 listen(pkpilot-mcp-host-event) 로 호스트와 통신한다', async () => {
    vi.resetModules();
    const invoke = vi.fn(async (cmd: string, args?: Record<string, unknown>) => ({ cmd, args }));
    const listened: { handler: ((message: { payload: unknown }) => void) | null } = { handler: null };
    const listen = vi.fn(async (event: string, cb: (message: { payload: unknown }) => void) => {
      void event;
      listened.handler = cb;
      return () => undefined;
    });
    vi.doMock('@tauri-apps/api/core', () => ({ invoke }));
    vi.doMock('@tauri-apps/api/event', () => ({ listen }));

    const { createTauriHostTransport } = await import('../mcp/tauri-host');
    const transport = await createTauriHostTransport();
    const received: unknown[] = [];
    const unsubscribe = transport.subscribe((payload) => received.push(payload));

    await transport.call('status', null);
    expect(invoke).toHaveBeenCalledWith('mcp_host_call', { method: 'status', params: null });
    expect(listen).toHaveBeenCalledWith('pkpilot-mcp-host-event', expect.any(Function));

    listened.handler?.({ payload: { type: 'approval-request', request: { requestId: 'ap-1' } } });
    expect(received).toEqual([{ type: 'approval-request', request: { requestId: 'ap-1' } }]);
    unsubscribe();
    vi.doUnmock('@tauri-apps/api/core');
    vi.doUnmock('@tauri-apps/api/event');
  });
});
