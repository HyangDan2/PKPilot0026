import { describe, expect, it, vi } from 'vitest';

import type {
  McpApprovalRequest,
  McpConnectionView,
  McpHostEvent,
  McpHostStatus,
  McpModuleView,
  McpRegisteredFileView,
  McpRegisterFileRequest,
  McpToolCallResult,
  OfficeMcpHostBridge,
} from '../mcp/contract';
import {
  MCP_ENABLED_STORAGE_KEY,
  McpIntegrationController,
  createMemoryPreferenceStore,
} from '../mcp/controller';
import { MCP_ERROR_HINTS } from '../mcp/contract';

/** 테스트용 호스트 더블 — 실제 stdio/HTTP·모듈 실행은 하지 않는다(경계 검증용). */
class FakeHost implements OfficeMcpHostBridge {
  readonly kind = 'native' as const;
  name = 'Fake Desktop Host';
  version = '9.9.9';
  readonly calls: string[] = [];
  module: McpModuleView = {
    moduleId: 'office',
    name: 'Office Standalone',
    version: '0.1.0',
    state: 'NOT_REGISTERED',
    toolCount: 0,
    registeredAt: null,
  };
  connection: McpConnectionView = {
    serverId: 'office',
    state: 'disconnected',
    generation: null,
    lastError: null,
  };
  files: McpRegisteredFileView[] = [];
  fail: {
    method: string;
    error: { code: string; message: string; recoverable?: boolean; documentUnchanged?: boolean };
  } | null = null;
  holdConnect = false;
  registerState: McpModuleView['state'] = 'ACTIVE';
  lastCall: { name: string; args: unknown } | null = null;
  toolResult: McpToolCallResult | null = null;
  lastToolResult: McpToolCallResult | null = null;
  readonly #listeners = new Set<(event: McpHostEvent) => void>();
  #pendingConnect: ((status: McpHostStatus) => void) | null = null;

  #status(): McpHostStatus {
    return {
      host: { name: this.name, version: this.version },
      module: this.module,
      connection: this.connection,
      files: this.files,
    };
  }

  #guard(method: string): void {
    this.calls.push(method);
    if (this.fail !== null && this.fail.method === method) {
      const error = this.fail.error;
      throw Object.assign(new Error(error.message), error);
    }
  }

  async status(): Promise<McpHostStatus> {
    this.#guard('status');
    return this.#status();
  }

  async registerModule(): Promise<McpHostStatus> {
    this.#guard('registerModule');
    if (this.registerState === 'REJECTED') {
      this.module = { ...this.module, state: 'REJECTED', toolCount: 0, registeredAt: null };
    } else {
      this.module = {
        ...this.module,
        state: this.registerState,
        toolCount: 118,
        registeredAt: '2026-12-24T00:00:00.000Z',
      };
    }
    return this.#status();
  }

  async unregisterModule(): Promise<McpHostStatus> {
    this.#guard('unregisterModule');
    this.module = { ...this.module, state: 'NOT_REGISTERED', toolCount: 0, registeredAt: null };
    return this.#status();
  }

  async connect(): Promise<McpHostStatus> {
    this.#guard('connect');
    if (this.holdConnect) {
      return new Promise<McpHostStatus>((resolve) => {
        this.#pendingConnect = (status) => resolve(status);
      });
    }
    const generation = (this.connection.generation ?? 0) + 1;
    this.connection = { serverId: 'office', state: 'connected', generation, lastError: null };
    return this.#status();
  }

  async reconnect(): Promise<McpHostStatus> {
    this.#guard('reconnect');
    const generation = (this.connection.generation ?? 0) + 1;
    this.connection = { serverId: 'office', state: 'connected', generation, lastError: null };
    return this.#status();
  }

  async cancel(): Promise<McpHostStatus> {
    this.#guard('cancel');
    if (this.#pendingConnect !== null) {
      const pending = this.#pendingConnect;
      this.#pendingConnect = null;
      this.connection = {
        ...this.connection,
        state: 'cancelled',
        generation: null,
        lastError: null,
      };
      pending(this.#status());
    }
    return this.#status();
  }

  async registerFile(request: McpRegisterFileRequest): Promise<McpHostStatus> {
    return this.addDocument(request);
  }

  async addDocument(request: McpRegisterFileRequest): Promise<McpHostStatus> {
    this.#guard('addDocument');
    this.files = [
      ...this.files,
      {
        fileId: `file:${this.files.length + 1}`,
        fileName: request.fileName,
        byteLength: request.byteLength,
        revision: request.revision,
        originalDigest: request.originalDigest,
      },
    ];
    return this.#status();
  }

  async removeDocument(fileId: string): Promise<McpHostStatus> {
    this.#guard('removeDocument');
    this.files = this.files.filter((file) => file.fileId !== fileId);
    return this.#status();
  }

  async start(): Promise<McpHostStatus> {
    this.#guard('start');
    this.module = { ...this.module, state: 'ACTIVE', toolCount: 124 };
    return this.#status();
  }

  async stop(): Promise<McpHostStatus> {
    this.#guard('stop');
    this.module = { ...this.module, state: 'DETACHED', toolCount: 0 };
    this.connection = { ...this.connection, state: 'disconnected', generation: null };
    return this.#status();
  }

  async disconnect(): Promise<McpHostStatus> {
    this.#guard('disconnect');
    this.module = { ...this.module, state: 'DETACHED', toolCount: 0 };
    this.connection = { ...this.connection, state: 'disconnected', generation: null, lastError: null };
    return this.#status();
  }

  async callTool(name: string, args: unknown): Promise<McpToolCallResult> {
    this.#guard('callTool');
    this.lastCall = { name, args };
    const result = this.toolResult ?? { tool: name, ok: true, structuredContent: {}, error: null };
    this.lastToolResult = result;
    return result;
  }

  async respondApproval(requestId: string, decision: 'allow' | 'deny'): Promise<void> {
    this.calls.push(`respondApproval:${requestId}:${decision}`);
    this.#emit({ type: 'approval-resolved', requestId, decision });
  }

  subscribe(listener: (event: McpHostEvent) => void): () => void {
    this.#listeners.add(listener);
    return () => {
      this.#listeners.delete(listener);
    };
  }

  #emit(event: McpHostEvent): void {
    for (const listener of this.#listeners) listener(event);
  }

  /** 테스트에서 호스트 이벤트(승인 요청 등)를 밀어 넣는다. */
  emitApproval(request: McpApprovalRequest): void {
    this.#emit({ type: 'approval-request', request });
  }
}

describe('R2.0 B — MCP 연동 컨트롤러 (브라우저 단독 · 호스트 없음)', () => {
  it('기본은 꺼짐이고 호스트가 없으면 어떤 실행도 시도하지 않는다', async () => {
    const controller = new McpIntegrationController({
      bridge: null,
      store: createMemoryPreferenceStore(false),
    });
    const initial = controller.getState();
    expect(initial.enabled).toBe(false);
    expect(initial.host.present).toBe(false);
    expect(initial.module.state).toBe('NOT_REGISTERED');
    expect(initial.connection.state).toBe('disconnected');
    expect(initial.feedback).toBeNull();

    await controller.setEnabled(true);
    const on = controller.getState();
    expect(on.enabled).toBe(true);
    expect(on.host.present).toBe(false);
    expect(on.feedback).toMatchObject({ kind: 'warn', code: 'NATIVE_HOST_REQUIRED' });
    expect(on.feedback?.text).toContain('네이티브 호스트');
  });

  it('호스트가 없으면 등록·연결·파일 등록이 NATIVE_HOST_REQUIRED로 거절된다(가짜 성공 없음)', async () => {
    const controller = new McpIntegrationController({
      bridge: null,
      store: createMemoryPreferenceStore(true),
    });
    for (const action of [
      () => controller.registerModule(),
      () => controller.unregisterModule(),
      () => controller.connect(),
      () => controller.reconnect(),
      () => controller.cancel(),
      () => controller.registerFile({ documentId: 'doc:1', fileName: 'a.xlsx', byteLength: 10, revision: null, originalDigest: null }),
    ]) {
      await action();
      const state = controller.getState();
      expect(state.feedback).toMatchObject({ kind: 'warn', code: 'NATIVE_HOST_REQUIRED' });
      expect(state.module.state).toBe('NOT_REGISTERED');
      expect(state.connection.state).toBe('disconnected');
      expect(state.files).toEqual([]);
      expect(state.busy).toBe('idle');
    }
  });

  it('끄면 OFF 안내만 남기고 저장소에 꺼짐을 쓴다', async () => {
    const store = createMemoryPreferenceStore(true);
    const controller = new McpIntegrationController({ bridge: null, store });
    expect(controller.getState().enabled).toBe(true);
    await controller.setEnabled(false);
    expect(controller.getState().enabled).toBe(false);
    expect(store.read()).toBe(false);
    expect(controller.getState().feedback).toMatchObject({ kind: 'info' });
  });

  it('꺼짐 상태의 호스트 동작은 MCP_OFF로 거절한다', async () => {
    const host = new FakeHost();
    const controller = new McpIntegrationController({ bridge: host, store: createMemoryPreferenceStore(false) });
    await controller.registerModule();
    expect(controller.getState().feedback).toMatchObject({ kind: 'warn', code: 'MCP_OFF' });
    expect(host.calls).toEqual([]);
  });
});

describe('R2.0 B — MCP 연동 컨트롤러 (네이티브 호스트 브리지)', () => {
  it('켜면 호스트 상태를 읽어 호스트 이름·버전을 표시한다', async () => {
    const host = new FakeHost();
    const controller = new McpIntegrationController({ bridge: host, store: createMemoryPreferenceStore(false) });
    expect(controller.getState().host).toEqual({ present: true, name: 'Fake Desktop Host', version: '9.9.9' });

    await controller.setEnabled(true);
    expect(host.calls).toEqual(['status']);
    expect(controller.getState().feedback).toMatchObject({ kind: 'ok' });
    expect(controller.getState().feedback?.text).toContain('Fake Desktop Host 9.9.9');
    expect(controller.getState().busy).toBe('idle');
  });

  it('모듈 등록 → 상태 ACTIVE·도구 수 반영 → 해제 → NOT_REGISTERED', async () => {
    const host = new FakeHost();
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    await controller.registerModule();
    expect(controller.getState().module).toMatchObject({ state: 'ACTIVE', toolCount: 118 });
    expect(controller.getState().feedback).toMatchObject({ kind: 'ok' });

    await controller.refresh();
    expect(controller.getState().module.state).toBe('ACTIVE');

    await controller.unregisterModule();
    expect(controller.getState().module).toMatchObject({ state: 'NOT_REGISTERED', toolCount: 0 });
    expect(host.calls).toEqual(['registerModule', 'status', 'unregisterModule']);
  });

  it('호스트가 REJECTED를 돌려주면 성공으로 포장하지 않고 경고로 남긴다', async () => {
    const host = new FakeHost();
    host.registerState = 'REJECTED';
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    await controller.registerModule();
    expect(controller.getState().module.state).toBe('REJECTED');
    expect(controller.getState().feedback).toMatchObject({ kind: 'warn', code: 'REJECTED' });
  });

  it('연결 → 재연결(세대 증가) → 오류 → 오류 코드·메시지를 남긴다', async () => {
    const host = new FakeHost();
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    await controller.connect();
    expect(controller.getState().connection).toMatchObject({ state: 'connected', generation: 1 });
    expect(controller.getState().feedback).toMatchObject({ kind: 'ok' });

    await controller.reconnect();
    expect(controller.getState().connection).toMatchObject({ state: 'connected', generation: 2 });

    host.fail = {
      method: 'connect',
      error: {
        code: 'SESSION_EXPIRED',
        message: '세션이 만료되었습니다',
        recoverable: true,
        documentUnchanged: true,
      },
    };
    await controller.connect();
    const failed = controller.getState();
    expect(failed.connection.state).toBe('error');
    expect(failed.connection.lastError).toEqual({
      code: 'SESSION_EXPIRED',
      message: '세션이 만료되었습니다',
      recoverable: true,
      documentUnchanged: true,
    });
    expect(failed.feedback).toMatchObject({ kind: 'error', code: 'SESSION_EXPIRED' });
    expect(failed.busy).toBe('idle');
  });

  it('연결 대기 중 취소하면 cancelled로 정리된다', async () => {
    const host = new FakeHost();
    host.holdConnect = true;
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    const pending = controller.connect();
    expect(controller.getState().busy).toBe('connecting');
    expect(controller.getState().connection.state).toBe('connecting');

    await controller.cancel();
    await pending;
    expect(controller.getState().busy).toBe('idle');
    expect(controller.getState().connection.state).toBe('cancelled');
    expect(host.calls).toEqual(['connect', 'cancel']);
    expect(controller.getState().feedback).toMatchObject({ kind: 'info' });
    expect(controller.getState().feedback?.text).toContain('취소');
  });

  it('현재 문서를 세션 파일로 등록하고, 빈 이름은 거절한다', async () => {
    const host = new FakeHost();
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    await controller.registerFile({ documentId: null, fileName: '   ', byteLength: 0, revision: null, originalDigest: null });
    expect(controller.getState().feedback).toMatchObject({ kind: 'warn', code: 'NO_FILE' });
    expect(host.calls).toEqual([]);

    await controller.registerFile({
      documentId: 'doc:abc',
      fileName: 'report.docx',
      byteLength: 2048,
      revision: 'sha256:deadbeef1234:2048',
      originalDigest: 'sha256:deadbeef',
    });
    expect(controller.getState().files).toHaveLength(1);
    expect(controller.getState().files[0]).toMatchObject({
      fileName: 'report.docx',
      byteLength: 2048,
      revision: 'sha256:deadbeef1234:2048',
      originalDigest: 'sha256:deadbeef',
    });
    expect(controller.getState().feedback).toMatchObject({ kind: 'ok' });
    expect(host.calls).toEqual(['addDocument']);
  });

  it('구독자는 상태 변화마다 새 스냅샷을 받고 구독 해제 뒤에는 받지 않는다', async () => {
    const host = new FakeHost();
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    const listener = vi.fn();
    const unsubscribe = controller.subscribe(listener);
    await controller.connect();
    expect(listener).toHaveBeenCalled();
    const last = listener.mock.calls[listener.mock.calls.length - 1]?.[0] as { connection: McpConnectionView };
    expect(last.connection.state).toBe('connected');
    const count = listener.mock.calls.length;
    unsubscribe();
    await controller.reconnect();
    expect(listener.mock.calls.length).toBe(count);
  });

  it('켜기/끄기 저장 키는 pkpilot0026.mcp.enabled다', () => {
    expect(MCP_ENABLED_STORAGE_KEY).toBe('pkpilot0026.mcp.enabled');
  });
});

describe('R2.0 P1-1 설치 경계 — 호스트/선택 모듈 오류를 정확히 표시한다', () => {
  it('미설치 상태 코드가 hostError·feedback 에 남고, 설치되면 지워진다', async () => {
    const host = new FakeHost();
    host.fail = {
      method: 'status',
      error: {
        code: 'MCP_MODULE_NOT_INSTALLED',
        message:
          '선택 모듈(Office MCP Module)이 설치되어 있지 않습니다 — 표준 설치 경로에서 manifest.json 을 찾지 못했습니다.',
      },
    };
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(false),
    });

    await controller.setEnabled(true);
    const failed = controller.getState();
    expect(failed.hostError).toMatchObject({ code: 'MCP_MODULE_NOT_INSTALLED' });
    expect(failed.feedback).toMatchObject({ kind: 'error', code: 'MCP_MODULE_NOT_INSTALLED' });
    expect(failed.feedback?.text).toContain('선택 모듈(Office MCP Module)이 설치되어 있지 않습니다');
    expect(failed.module.state).toBe('NOT_REGISTERED');
    expect(failed.connection.state).toBe('disconnected');

    // 설치 후 상태 조회가 성공하면 hostError 가 지워진다.
    host.fail = null;
    await controller.refresh();
    expect(controller.getState().hostError).toBeNull();
    expect(controller.getState().feedback?.kind).toBe('info');
  });

  it('설치 경계 7개 코드 모두 한국어 안내(MCP_ERROR_HINTS)를 가진다', () => {
    const codes = [
      'MCP_MODULE_NOT_INSTALLED',
      'MCP_MODULE_MANIFEST_INVALID',
      'MCP_MODULE_CORRUPT',
      'MCP_RUNTIME_MISSING',
      'MCP_RUNTIME_INCOMPATIBLE',
      'MCP_SDK_MISSING',
      'MCP_SDK_INCOMPATIBLE',
    ];
    for (const code of codes) {
      const hint = MCP_ERROR_HINTS[code];
      expect(hint, code).toBeDefined();
      expect(hint, code).toMatch(/[가-힣]/);
    }
  });

  it('설치 경계 코드가 아닌 도구 오류는 hostError 를 바꾸지 않는다', async () => {
    const host = new FakeHost();
    const controller = new McpIntegrationController({
      bridge: host,
      store: createMemoryPreferenceStore(true),
    });
    await controller.registerModule();
    await controller.connect();
    expect(controller.getState().hostError).toBeNull();
    host.fail = { method: 'callTool', error: { code: 'PATH_OUTSIDE_WORKSPACE', message: '허용 목록 밖 경로' } };
    await controller.callTool('office_document_open', {});
    expect(controller.getState().hostError).toBeNull();
    expect(controller.getState().feedback).toMatchObject({ kind: 'error', code: 'PATH_OUTSIDE_WORKSPACE' });
  });
});
