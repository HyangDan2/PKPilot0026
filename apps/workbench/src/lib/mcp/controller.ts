/**
 * MCP 연동 컨트롤러 — 선택 모듈의 켜기/끄기, 등록/해제, 기동/정지, 연결/재연결/해제/취소,
 * 허용 파일 등록/해제, 도구 호출(승인 UI 포함)을 **호스트 브리지 하나**에 위임하고
 * UI가 그릴 스냅샷만 관리한다(React 비의존, Vitest에서 가짜 브리지로 전 상태 전이를 검증한다).
 *
 * 브라우저 단독 빌드(bridge === null):
 *  - 켜면 "네이티브 호스트 없음" 경고만 남기고 아무 실행도 시도하지 않는다.
 *  - 등록·연결·파일 등록·도구 호출은 모두 `NATIVE_HOST_REQUIRED`로 거절된다(가짜 성공 없음).
 */

import {
  MCP_OFFICE_MODULE_ID,
  MCP_OFFICE_MODULE_NAME,
  MCP_OFFICE_MODULE_VERSION,
  describeMcpError,
  type McpApprovalDecision,
  type McpApprovalRequest,
  type McpConnectionPhase,
  type McpConnectionView,
  type McpFeedback,
  type McpHostError,
  type McpHostEvent,
  type McpHostServerView,
  type McpHostStatus,
  type McpModuleState,
  type McpModuleView,
  type McpRegisteredFileView,
  type McpRegisterFileRequest,
  type McpToolCallResult,
  type OfficeMcpHostBridge,
} from './contract';

export const MCP_ENABLED_STORAGE_KEY = 'pkpilot0026.mcp.enabled';
export const MCP_SERVER_ID = 'office-standalone';

export type McpBusy =
  | 'idle'
  | 'attaching'
  | 'refreshing'
  | 'registering'
  | 'unregistering'
  | 'starting'
  | 'stopping'
  | 'disconnecting'
  | 'removing-file'
  | 'connecting'
  | 'reconnecting'
  | 'registering-file'
  | 'calling-tool'
  | 'approving';

export interface McpPreferenceStore {
  read(): boolean;
  write(enabled: boolean): void;
}

export interface McpIntegrationState {
  readonly enabled: boolean;
  readonly host: { readonly present: boolean; readonly name: string | null; readonly version: string | null };
  /** R2.0 P1-1 잔여 교정 — 호스트·선택 모듈 설치 경계 오류(미설치·손상·런타임·SDK). 정상이면 null. */
  readonly hostError: McpHostError | null;
  readonly busy: McpBusy;
  readonly module: McpModuleView;
  readonly connection: McpConnectionView;
  readonly files: readonly McpRegisteredFileView[];
  readonly feedback: McpFeedback | null;
  /** 네이티브 호스트의 MCP 서버 프로세스 상태. */
  readonly server: McpHostServerView;
  /** UI 승인을 기다리는 요청(앞의 것이 현재 표시 대상). */
  readonly pendingApprovals: readonly McpApprovalRequest[];
  /** 마지막 도구 호출 결과 — UI가 코드·메시지를 그대로 보여 준다. */
  readonly lastToolResult: McpToolCallResult | null;
}

export interface McpIntegrationDeps {
  /** 네이티브 호스트 브리지 — 브라우저 단독 빌드는 `null`. */
  readonly bridge: OfficeMcpHostBridge | null;
  /** 켜기/끄기 영속 저장소(기본: localStorage). */
  readonly store?: McpPreferenceStore;
}

/** localStorage 기반 저장소 — 접근 불가(프라이빗 모드)면 꺼짐으로 폴백한다. */
export function createLocalPreferenceStore(): McpPreferenceStore {
  return {
    read(): boolean {
      try {
        return window.localStorage.getItem(MCP_ENABLED_STORAGE_KEY) === 'true';
      } catch {
        return false;
      }
    },
    write(enabled: boolean): void {
      try {
        window.localStorage.setItem(MCP_ENABLED_STORAGE_KEY, enabled ? 'true' : 'false');
      } catch {
        /* 저장 실패는 무시 — 이번 세션의 켜짐/꺼짐은 유지된다 */
      }
    },
  };
}

export function createMemoryPreferenceStore(initial = false): McpPreferenceStore {
  let value = initial;
  return {
    read: () => value,
    write: (enabled) => {
      value = enabled;
    },
  };
}

export const MODULE_STATE_LABEL: Readonly<Record<McpModuleState, string>> = {
  NOT_REGISTERED: '미등록',
  DISCOVERED: '발견',
  VERIFIED: '검증됨',
  INSTALLED: '설치됨',
  ATTACHING: '부착 중',
  ACTIVE: '활성',
  DRAINING: '정리 중',
  DETACHED: '해제됨',
  FAILED: '실패',
  REJECTED: '거부됨',
};

export const CONNECTION_PHASE_LABEL: Readonly<Record<McpConnectionPhase, string>> = {
  disconnected: '연결 안 됨',
  connecting: '연결 중',
  connected: '연결됨',
  reconnecting: '재연결 중',
  cancelled: '취소됨',
  error: '오류',
};

function pendingModule(): McpModuleView {
  return {
    moduleId: MCP_OFFICE_MODULE_ID,
    name: MCP_OFFICE_MODULE_NAME,
    version: MCP_OFFICE_MODULE_VERSION,
    state: 'NOT_REGISTERED',
    toolCount: 0,
    registeredAt: null,
  };
}

function pendingConnection(): McpConnectionView {
  return { serverId: MCP_SERVER_ID, state: 'disconnected', generation: null, lastError: null };
}

function pendingServer(): McpHostServerView {
  return { state: 'stopped', pid: null, transport: 'stdio' };
}

function hostErrorOf(cause: unknown): McpHostError {
  if (typeof cause === 'object' && cause !== null) {
    const record = cause as {
      code?: unknown;
      message?: unknown;
      recoverable?: unknown;
      documentUnchanged?: unknown;
      details?: unknown;
    };
    const code = typeof record.code === 'string' && record.code !== '' ? record.code : 'HOST_ERROR';
    const message =
      typeof record.message === 'string' && record.message !== '' ? record.message : String(cause);
    return {
      code,
      message,
      ...(typeof record.recoverable === 'boolean' ? { recoverable: record.recoverable } : {}),
      ...(typeof record.documentUnchanged === 'boolean'
        ? { documentUnchanged: record.documentUnchanged }
        : {}),
      ...(record.details === undefined ? {} : { details: record.details }),
    };
  }
  return { code: 'HOST_ERROR', message: String(cause) };
}

function connectionFeedback(connection: McpConnectionView, label: string): McpFeedback {
  switch (connection.state) {
    case 'connected':
      return {
        kind: 'ok',
        code: null,
        text: `${label} — 연결됨(세대 ${connection.generation ?? '-'}).`,
      };
    case 'cancelled':
      return { kind: 'info', code: null, text: '연결을 취소했습니다.' };
    case 'error':
      return {
        kind: 'error',
        code: connection.lastError?.code ?? 'HOST_ERROR',
        text: `연결 오류 — ${describeMcpError(connection.lastError ?? { code: 'HOST_ERROR', message: '알 수 없는 오류' })}`,
      };
    default:
      return { kind: 'info', code: null, text: `${label} 뒤 연결 상태 — ${connection.state}.` };
  }
}

function toolResultFeedback(result: McpToolCallResult): McpFeedback {
  if (result.ok) {
    const meta = (result.structuredContent?.['meta'] ?? {}) as Record<string, unknown>;
    const revisionAfter = typeof meta['revisionAfter'] === 'string' ? meta['revisionAfter'] : null;
    const saved = (result.structuredContent?.['saved'] ?? {}) as Record<string, unknown>;
    const savedRevision = typeof saved['revision'] === 'string' ? saved['revision'] : null;
    const revision = revisionAfter ?? savedRevision;
    return {
      kind: 'ok',
      code: null,
      text: `도구 ${result.tool} 실행 성공${revision === null ? '' : ` — revision ${revision}`}.`,
    };
  }
  const error = result.error ?? { code: 'HOST_ERROR', message: '알 수 없는 오류' };
  return { kind: 'error', code: error.code, text: `도구 ${result.tool} 실패 — ${describeMcpError(error)}` };
}

const NATIVE_HOST_ONLY_TEXT =
  '네이티브 호스트가 없습니다 — 브라우저 단독 빌드는 셸 명령·로컬 서버를 실행하지 않습니다. MCP 모듈 실행은 네이티브 호스트(데스크톱 셸)에서만 가능합니다.';

/** 호스트·설치 경계 오류 코드 — UI 가 `mcp-host-error` 로 정확히 표시한다. */
const HOST_BOUNDARY_CODES: readonly string[] = [
  'NATIVE_HOST_UNAVAILABLE',
  'MCP_MODULE_NOT_INSTALLED',
  'MCP_MODULE_MANIFEST_INVALID',
  'MCP_MODULE_CORRUPT',
  'MCP_RUNTIME_MISSING',
  'MCP_RUNTIME_INCOMPATIBLE',
  'MCP_SDK_MISSING',
  'MCP_SDK_INCOMPATIBLE',
];

export function isHostBoundaryCode(code: string): boolean {
  return HOST_BOUNDARY_CODES.includes(code);
}

export class McpIntegrationController {
  readonly #bridge: OfficeMcpHostBridge | null;
  readonly #store: McpPreferenceStore;
  readonly #listeners = new Set<(state: McpIntegrationState) => void>();
  readonly #unsubscribeHost: (() => void) | null = null;
  #state: McpIntegrationState;
  /** 문서 열기마다 새 documentId를 만든다(닫고 재개방 시 세션 상 문서 id 충돌 방지). */
  #openSequence = 0;

  constructor(deps: McpIntegrationDeps) {
    this.#bridge = deps.bridge;
    this.#store = deps.store ?? createLocalPreferenceStore();
    this.#state = {
      enabled: this.#store.read(),
      host:
        deps.bridge === null
          ? { present: false, name: null, version: null }
          : { present: true, name: deps.bridge.name, version: deps.bridge.version },
      hostError: null,
      busy: 'idle',
      module: pendingModule(),
      connection: pendingConnection(),
      files: [],
      feedback: null,
      server: pendingServer(),
      pendingApprovals: [],
      lastToolResult: null,
    };
    if (deps.bridge !== null) {
      this.#unsubscribeHost = deps.bridge.subscribe((event) => this.#onHostEvent(event));
    }
  }

  /** 구독 포함 정리(패널 언마운트 시). */
  dispose(): void {
    this.#unsubscribeHost?.();
    this.#listeners.clear();
  }

  getState(): McpIntegrationState {
    return this.#state;
  }

  subscribe(listener: (state: McpIntegrationState) => void): () => void {
    this.#listeners.add(listener);
    return () => {
      this.#listeners.delete(listener);
    };
  }

  #update(patch: Partial<McpIntegrationState>): void {
    this.#state = { ...this.#state, ...patch };
    for (const listener of this.#listeners) listener(this.#state);
  }

  #feedback(feedback: McpFeedback): void {
    this.#update({ feedback });
  }

  #applyStatus(status: McpHostStatus, patch: Partial<McpIntegrationState> = {}): void {
    this.#update({
      ...patch,
      host: { present: true, name: status.host.name, version: status.host.version },
      hostError: null,
      module: status.module,
      connection: status.connection,
      files: status.files,
      ...(status.server === undefined ? {} : { server: status.server }),
    });
  }

  #fail(label: string, cause: unknown, patch: Partial<McpIntegrationState> = {}): void {
    const error = hostErrorOf(cause);
    this.#update({
      ...patch,
      ...(isHostBoundaryCode(error.code) ? { hostError: error } : {}),
      feedback: {
        kind: 'error',
        code: error.code,
        text: `${label} 실패 — ${describeMcpError(error)}`,
      },
    });
  }

  #onHostEvent(event: McpHostEvent): void {
    if (event.type === 'approval-request') {
      const existing = this.#state.pendingApprovals.some(
        (request) => request.requestId === event.request.requestId,
      );
      if (existing) return;
      this.#update({
        pendingApprovals: [...this.#state.pendingApprovals, event.request],
        feedback: {
          kind: 'info',
          code: null,
          text: `호스트 승인 요청 — ${event.request.tool} (${event.request.effect}/${event.request.permission}). 허용 또는 거절을 고르세요.`,
        },
      });
      return;
    }
    if (event.type === 'approval-resolved') {
      this.#update({
        pendingApprovals: this.#state.pendingApprovals.filter(
          (request) => request.requestId !== event.requestId,
        ),
      });
    }
  }

  #requireEnabled(): boolean {
    if (this.#state.enabled) return true;
    this.#feedback({
      kind: 'warn',
      code: 'MCP_OFF',
      text: 'MCP 연동이 꺼져 있습니다 — 먼저 MCP 연동을 켜세요. 독립 Office 실행에는 영향이 없습니다.',
    });
    return false;
  }

  #requireHost(): OfficeMcpHostBridge | null {
    if (this.#bridge !== null) return this.#bridge;
    this.#feedback({ kind: 'warn', code: 'NATIVE_HOST_REQUIRED', text: NATIVE_HOST_ONLY_TEXT });
    return null;
  }

  /** 상태를 조용히 다시 읽어 파일의 MCP 문서 상태(revision) 등을 맞춘다. */
  async #refreshStatusSilently(): Promise<void> {
    if (this.#bridge === null) return;
    try {
      const status = await this.#bridge.status();
      this.#applyStatus(status);
    } catch {
      /* 조용히 무시 — 다음 명시적 새로고침에서 표시된다 */
    }
  }

  /** 켜기/끄기 — 끄기는 호스트를 건드리지 않는다(호스트 상태는 명시적 등록 해제로만 바뀐다). */
  async setEnabled(next: boolean): Promise<void> {
    this.#store.write(next);
    if (!next) {
      this.#update({
        enabled: false,
        busy: 'idle',
        feedback: { kind: 'info', code: null, text: 'MCP 연동을 껐습니다 — 독립 Office 실행은 MCP 없이 그대로 동작합니다.' },
      });
      return;
    }
    this.#update({ enabled: true, feedback: null });
    if (this.#bridge === null) {
      this.#feedback({
        kind: 'warn',
        code: 'NATIVE_HOST_REQUIRED',
        text: '네이티브 호스트가 없어 MCP 모듈을 부착하지 않았습니다 — 브라우저 단독 빌드는 셸 명령·로컬 서버를 실행하지 않으며, 독립 Office 기능은 그대로 동작합니다.',
      });
      return;
    }
    this.#update({ busy: 'attaching' });
    try {
      const status = await this.#bridge.status();
      this.#applyStatus(status, {
        busy: 'idle',
        feedback: {
          kind: 'ok',
          code: null,
          text: `MCP 연동을 켰습니다 — 네이티브 호스트 ${status.host.name} ${status.host.version} 연결됨.`,
        },
      });
    } catch (cause) {
      this.#fail('MCP 연동 켜기', cause, { busy: 'idle' });
    }
  }

  async refresh(): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    this.#update({ busy: 'refreshing' });
    try {
      const status = await bridge.status();
      this.#applyStatus(status, {
        busy: 'idle',
        feedback: {
          kind: 'info',
          code: null,
          text: `호스트 상태를 새로 읽었습니다 — 모듈 ${status.module.state} · 연결 ${status.connection.state}.`,
        },
      });
    } catch (cause) {
      this.#fail('상태 새로고침', cause, { busy: 'idle' });
    }
  }

  async registerModule(): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    this.#update({ busy: 'registering' });
    try {
      const status = await bridge.registerModule();
      const rejected = status.module.state === 'FAILED' || status.module.state === 'REJECTED';
      this.#applyStatus(status, {
        busy: 'idle',
        feedback: rejected
          ? {
              kind: 'warn',
              code: status.module.state,
              text: `모듈 등록 거부 — ${status.module.state} · 도구 ${status.module.toolCount}개.`,
            }
          : {
              kind: 'ok',
              code: null,
              text: `Office 모듈 등록 결과 — ${status.module.state} · 도구 ${status.module.toolCount}개.`,
            },
      });
    } catch (cause) {
      this.#fail('모듈 등록', cause, { busy: 'idle' });
      await this.#refreshStatusSilently();
    }
  }

  async unregisterModule(): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    this.#update({ busy: 'unregistering' });
    try {
      const status = await bridge.unregisterModule();
      this.#applyStatus(status, {
        busy: 'idle',
        pendingApprovals: [],
        feedback: {
          kind: 'ok',
          code: null,
          text: `Office 모듈 등록을 해제했습니다 — ${status.module.state} · 도구 ${status.module.toolCount}개.`,
        },
      });
    } catch (cause) {
      this.#fail('모듈 등록 해제', cause, { busy: 'idle' });
    }
  }

  /** 등록된 모듈의 MCP 서버 프로세스를 기동한다(정지 뒤 재기동). */
  async startModule(): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    this.#update({ busy: 'starting' });
    try {
      const status = await bridge.start();
      this.#applyStatus(status, {
        busy: 'idle',
        feedback: {
          kind: 'ok',
          code: null,
          text: `Office 모듈 서버를 기동했습니다 — ${status.module.state} · 도구 ${status.module.toolCount}개.`,
        },
      });
    } catch (cause) {
      this.#fail('모듈 기동', cause, { busy: 'idle' });
      await this.#refreshStatusSilently();
    }
  }

  /** 등록은 유지한 채 MCP 서버 프로세스만 정지한다. */
  async stopModule(): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    this.#update({ busy: 'stopping' });
    try {
      const status = await bridge.stop();
      this.#applyStatus(status, {
        busy: 'idle',
        pendingApprovals: [],
        feedback: {
          kind: 'ok',
          code: null,
          text: `Office 모듈 서버를 정지했습니다 — ${status.module.state}.`,
        },
      });
    } catch (cause) {
      this.#fail('모듈 정지', cause, { busy: 'idle' });
    }
  }

  async connect(): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    this.#update({
      busy: 'connecting',
      connection: { ...this.#state.connection, state: 'connecting', lastError: null },
    });
    try {
      const status = await bridge.connect();
      this.#applyStatus(status, {
        busy: 'idle',
        feedback: connectionFeedback(status.connection, '연결'),
      });
    } catch (cause) {
      const error = hostErrorOf(cause);
      this.#fail('연결', cause, {
        busy: 'idle',
        connection: { ...this.#state.connection, state: 'error', lastError: error },
      });
    }
  }

  async disconnect(): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    this.#update({ busy: 'disconnecting' });
    try {
      const status = await bridge.disconnect();
      this.#applyStatus(status, {
        busy: 'idle',
        pendingApprovals: [],
        feedback: { kind: 'info', code: null, text: 'MCP 세션 연결을 해제했습니다.' },
      });
    } catch (cause) {
      this.#fail('연결 해제', cause, { busy: 'idle' });
    }
  }

  async reconnect(): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    this.#update({
      busy: 'reconnecting',
      pendingApprovals: [],
      connection: { ...this.#state.connection, state: 'reconnecting', lastError: null },
    });
    try {
      const status = await bridge.reconnect();
      this.#applyStatus(status, {
        busy: 'idle',
        feedback: connectionFeedback(status.connection, '재연결'),
      });
    } catch (cause) {
      const error = hostErrorOf(cause);
      this.#fail('재연결', cause, {
        busy: 'idle',
        connection: { ...this.#state.connection, state: 'error', lastError: error },
      });
    }
  }

  /** 진행 중 연결/호출 취소 — 연결 대기 중에도 호출할 수 있다(busy를 잠그지 않는다). */
  async cancel(): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    const hadPendingApproval = this.#state.pendingApprovals.length > 0;
    const priorBusy = this.#state.busy;
    try {
      const status = await bridge.cancel();
      const text =
        status.connection.state === 'cancelled'
          ? '진행 중 연결을 취소했습니다.'
          : hadPendingApproval || priorBusy === 'calling-tool'
            ? '진행 중 도구 호출을 취소했습니다 — 문서는 변경되지 않았습니다.'
            : `취소 요청 뒤 연결 상태 — ${status.connection.state}.`;
      this.#applyStatus(status, {
        pendingApprovals: [],
        feedback: { kind: 'info', code: null, text },
      });
    } catch (cause) {
      this.#fail('취소', cause);
    }
  }

  /** 허용 파일 등록 — 호스트가 사용자가 연 파일로 확인한 경우에만 workspace 에 넣는다. */
  async addDocument(file: McpRegisterFileRequest): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    if (file.fileName.trim() === '') {
      this.#feedback({ kind: 'warn', code: 'NO_FILE', text: '등록할 문서가 없습니다 — 먼저 문서를 여세요.' });
      return;
    }
    this.#update({ busy: 'registering-file' });
    try {
      const status = await bridge.addDocument(file);
      this.#applyStatus(status, {
        busy: 'idle',
        feedback: {
          kind: 'ok',
          code: null,
          text: `현재 문서를 MCP 허용 파일로 등록했습니다 — ${file.fileName} (허용 ${status.files.length}건).`,
        },
      });
    } catch (cause) {
      this.#fail('파일 등록', cause, { busy: 'idle' });
      await this.#refreshStatusSilently();
    }
  }

  /** 호환 별칭 — 기존 호출부(테스트·문서)가 쓴 이름. */
  async registerFile(file: McpRegisterFileRequest): Promise<void> {
    await this.addDocument(file);
  }

  async removeDocument(fileId: string): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    this.#update({ busy: 'removing-file' });
    try {
      const status = await bridge.removeDocument(fileId);
      this.#applyStatus(status, {
        busy: 'idle',
        feedback: {
          kind: 'ok',
          code: null,
          text: `허용 파일을 해제했습니다 — ${fileId} (허용 ${status.files.length}건).`,
        },
      });
    } catch (cause) {
      this.#fail('허용 파일 해제', cause, { busy: 'idle' });
    }
  }

  /** UI 승인/거절 결정을 호스트로 보낸다 — 실제 MCP 모듈의 approval 훅이 이 결정을 기다린다. */
  async decideApproval(decision: McpApprovalDecision): Promise<void> {
    if (!this.#requireEnabled()) return;
    const bridge = this.#requireHost();
    if (bridge === null) return;
    const request = this.#state.pendingApprovals[0];
    if (request === undefined) {
      this.#feedback({ kind: 'warn', code: 'NO_APPROVAL', text: '대기 중인 승인 요청이 없습니다.' });
      return;
    }
    this.#update({ busy: this.#state.busy });
    try {
      await bridge.respondApproval(request.requestId, decision);
      this.#update({
        pendingApprovals: this.#state.pendingApprovals.filter((item) => item.requestId !== request.requestId),
        feedback: {
          kind: decision === 'allow' ? 'ok' : 'info',
          code: null,
          text:
            decision === 'allow'
              ? `도구 ${request.tool} 실행을 허용했습니다.`
              : `도구 ${request.tool} 실행을 거절했습니다.`,
        },
      });
    } catch (cause) {
      this.#fail('승인 전달', cause);
    }
  }

  /** MCP 세션으로 도구 하나를 실제 호출한다(ask 도구는 승인 이벤트 → UI 승인 → 결과). */
  async callTool(name: string, args: unknown): Promise<McpToolCallResult | null> {
    if (!this.#requireEnabled()) return null;
    const bridge = this.#requireHost();
    if (bridge === null) return null;
    if (name.trim() === '') {
      this.#feedback({ kind: 'warn', code: 'NO_TOOL', text: '호출할 도구 이름이 비어 있습니다.' });
      return null;
    }
    if (this.#state.connection.state !== 'connected') {
      this.#feedback({
        kind: 'warn',
        code: 'NOT_CONNECTED',
        text: 'MCP 세션이 연결되어 있지 않습니다 — 먼저 연결하세요.',
      });
      return null;
    }
    if (this.#state.busy !== 'idle') {
      this.#feedback({ kind: 'warn', code: 'BUSY', text: '다른 작업이 진행 중입니다 — 끝난 뒤 다시 시도하세요.' });
      return null;
    }
    this.#update({ busy: 'calling-tool', lastToolResult: null, feedback: null });
    try {
      const result = await bridge.callTool(name, args);
      this.#update({
        busy: 'idle',
        lastToolResult: result,
        pendingApprovals: [],
        feedback: toolResultFeedback(result),
      });
      await this.#refreshStatusSilently();
      return result;
    } catch (cause) {
      this.#fail('도구 호출', cause, { busy: 'idle', pendingApprovals: [] });
      await this.#refreshStatusSilently();
      return null;
    }
  }

  #fileOf(fileId: string): McpRegisteredFileView | null {
    return this.#state.files.find((file) => file.fileId === fileId) ?? null;
  }

  #requireOpenDocument(fileId: string): McpRegisteredFileView | null {
    const file = this.#fileOf(fileId);
    if (file === null) {
      this.#feedback({ kind: 'warn', code: 'DOCUMENT_NOT_FOUND', text: `허용 파일 ${fileId}을(를) 찾지 못했습니다.` });
      return null;
    }
    if (file.mcpDocument === undefined || file.mcpDocument === null) {
      this.#feedback({
        kind: 'warn',
        code: 'DOCUMENT_NOT_FOUND',
        text: `${file.fileName}은(는) 아직 MCP 세션에 열려 있지 않습니다 — 먼저 "열기"를 하세요.`,
      });
      return null;
    }
    return file;
  }

  /** 허용 파일을 MCP 세션 문서로 연다(`office_document_open`). */
  async openDocument(fileId: string): Promise<McpToolCallResult | null> {
    const file = this.#fileOf(fileId);
    if (file === null || file.workspaceId == null || file.path == null) {
      this.#feedback({ kind: 'warn', code: 'DOCUMENT_NOT_FOUND', text: `허용 파일 ${fileId}을(를) 찾지 못했습니다.` });
      return null;
    }
    this.#openSequence += 1;
    const documentId = `mcp:${file.fileId}:${this.#openSequence}`;
    return await this.callTool('office_document_open', {
      workspaceId: file.workspaceId,
      path: file.path,
      documentId,
    });
  }

  async validateDocument(fileId: string): Promise<McpToolCallResult | null> {
    const file = this.#requireOpenDocument(fileId);
    if (file === null) return null;
    return await this.callTool('office_document_validate', { documentId: file.mcpDocument!.documentId });
  }

  async saveDocument(fileId: string): Promise<McpToolCallResult | null> {
    const file = this.#requireOpenDocument(fileId);
    if (file === null) return null;
    return await this.callTool('office_document_save', {
      documentId: file.mcpDocument!.documentId,
      expectedRevision: file.mcpDocument!.revision,
    });
  }

  async closeDocument(fileId: string): Promise<McpToolCallResult | null> {
    const file = this.#requireOpenDocument(fileId);
    if (file === null) return null;
    return await this.callTool('office_document_close', { documentId: file.mcpDocument!.documentId });
  }

  /** 닫고 다시 연다 — 저장된 디스크 바이트로 재개방되어 편집 반영을 확인할 수 있다. */
  async reopenDocument(fileId: string): Promise<McpToolCallResult | null> {
    const file = this.#requireOpenDocument(fileId);
    if (file === null) return null;
    const closed = await this.callTool('office_document_close', { documentId: file.mcpDocument!.documentId });
    if (closed === null || !closed.ok) return closed;
    return await this.openDocument(fileId);
  }
}
