/**
 * R2.0 P1-1 — 실제 네이티브 호스트(Desktop sidecar) 코어.
 *
 * 이 클래스가 데스크톱의 `__PKPILOT_MCP_HOST__` 뒤에 있는 실제 구현이다:
 *  - MCP 서버를 **실제 child process**로 띄운다 — 기본은 로컬 stdio(`@modelcontextprotocol/sdk`
 *    `StdioClientTransport`), 옵션으로 loopback+Bearer Streamable HTTP.
 *  - 서버 프로세스 안에서는 Pickle A의 `@pkpilot0026/office-mcp-module`(`createOfficeMcpModule`)을
 *    frozen `MCPilot0001` Runtime(`McpilotRuntime` + `startStdioTransport`/`startHttpServer`)에
 *    그대로 올린다(`office-mcp-server-child.ts`). 새 MCP 프레임워크·별도 엔진 없음.
 *  - 승인: 모듈의 `approval` 훅이 자식 → 제어 소켓 → 호스트 → 이벤트(approval-request) → UI 승인/거절
 *    → 호스트 → 제어 소켓 → 자식 훅 반환. 합성 훅으로 우회하지 않는다.
 *  - 허용 파일: 셸이 기록한 "사용자가 연 파일"(noteOpenedFile: 경로·sha256)과 대조된 파일만
 *    workspace 로 등록하고, 모든 `office_document_open/create` 호출을 그 허용 목록으로 거른다.
 *  - 모듈 등록/해제·기동/정지·연결/해제/재연결·취소·저장/재개방 상태 추적을 이 코어가 소유한다.
 *
 * 프로세스 경계: 호스트는 stdin/stdout JSON-line RPC(요청 → 응답, 이벤트 푸시)로 Tauri 셸/테스트
 * 하네스와만 대화한다. 이 라이브러리 자체는 어떤 네트워크 리스너도 열지 않는다(MCP HTTP 모드는
 * 자식 프로세스가 127.0.0.1 loopback + Bearer로만 연다).
 */

import { spawn, type ChildProcess } from 'node:child_process';
import { randomBytes, randomUUID } from 'node:crypto';
import { readFile, unlink } from 'node:fs/promises';
import { createServer, type Server, type Socket } from 'node:net';
import { tmpdir } from 'node:os';
import { basename, dirname, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

import { sha256Hex } from '@pkpilot0026/core';

import {
  HOST_NAME,
  HOST_VERSION,
  MODULE_ID,
  MODULE_NAME,
  MODULE_VERSION,
  SERVER_ID,
  type HostApprovalRequest,
  type HostConnectionPhase,
  type HostDocumentState,
  type HostEvent,
  type HostFileView,
  type HostModuleState,
  type HostStatus,
  type HostTransportKind,
  type McpHostErrorEnvelope,
} from './protocol';

const here = dirname(fileURLToPath(import.meta.url));
const DEFAULT_REPO_ROOT = resolve(here, '../../..');

const OFFICE_EXTENSIONS = new Set(['xlsx', 'pptx', 'docx']);
const READY_TIMEOUT_MS = 30_000;
const CLOSE_GRACE_MS = 3_000;
const DIGEST_PATTERN = /^(?:sha256:)?([0-9a-fA-F]{64})$/;

/** 호스트가 발급하는 오류 봉투를 가진 예외(호스트 레이어 코드 포함). */
export class HostError extends Error {
  readonly code: string;
  readonly recoverable: boolean;
  readonly documentUnchanged: boolean;
  readonly details?: unknown;

  constructor(
    code: string,
    message: string,
    options: { recoverable?: boolean; documentUnchanged?: boolean; details?: unknown } = {},
  ) {
    super(message);
    this.name = 'HostError';
    this.code = code;
    this.recoverable = options.recoverable ?? true;
    this.documentUnchanged = options.documentUnchanged ?? true;
    if (options.details !== undefined) this.details = options.details;
  }

  toEnvelope(): McpHostErrorEnvelope {
    return {
      code: this.code,
      message: this.message,
      recoverable: this.recoverable,
      documentUnchanged: this.documentUnchanged,
      ...(this.details === undefined ? {} : { details: this.details }),
    };
  }
}

export interface OfficeMcpHostOptions {
  /** frozen MCPilot0001 체크아웃 절대 경로(런타임·transport dist). */
  readonly mcpilotDir: string;
  readonly transport?: HostTransportKind;
  readonly hostName?: string;
  readonly hostVersion?: string;
  /** 저장소 루트(tsx CLI·자식 스크립트 위치). 기본은 이 파일 기준 리포지토리 루트. */
  readonly repoRoot?: string;
  /** 설치된 선택 모듈 디렉터리(독립 번들 실행 시 `host/office-mcp-host.mjs` 의 부모). */
  readonly moduleDir?: string;
  /** true 면 소스 checkout 대신 **설치된 번들**(esbuild 산출 `.mjs`)로 실행한다 — tsx 불필요. */
  readonly bundled?: boolean;
  /** 로그 sink(기본은 버림 — CLI가 stderr로 연결한다). */
  readonly log?: (message: string) => void;
}

interface LedgerEntry {
  readonly path: string;
  fileName: string;
  byteLength: number;
  /** 마지막으로 셸이 관찰한(열기/저장) 파일 지문. */
  digest: string;
  /** 이 경로에 대해 셸이 관찰한 적이 있는 지문 이력(열기 뒤 저장 등). */
  readonly seen: Set<string>;
}

interface AllowedDocument {
  readonly fileId: string;
  readonly workspaceId: string;
  readonly path: string;
  readonly root: string;
  readonly relativePath: string;
  readonly fileName: string;
  readonly byteLength: number;
  readonly revision: string | null;
  readonly originalDigest: string;
  mcpDocument: HostDocumentState | null;
}

interface McpClientSession {
  readonly client: McpSdkClient;
  readonly transport: { close?: () => Promise<void> | void };
  readonly pid: number | null;
  readonly toolCount: number;
  readonly child?: ChildProcess;
  readonly url?: string;
  readonly token?: string;
}

interface McpSdkClient {
  connect(transport: unknown): Promise<void>;
  listTools(): Promise<{ tools?: Array<{ name: string }> }>;
  callTool(
    params: { name: string; arguments: unknown },
    resultSchema?: unknown,
    options?: { signal?: AbortSignal; timeout?: number },
  ): Promise<{
    isError?: boolean;
    structuredContent?: Record<string, unknown>;
    content?: Array<{ type: string; text?: string }>;
  }>;
  close(): Promise<void>;
}

interface McpSdk {
  readonly Client: new (info: { name: string; version: string }) => McpSdkClient;
  readonly StdioClientTransport: new (params: unknown) => unknown;
  readonly StreamableHTTPClientTransport: new (url: URL, options?: unknown) => unknown;
}

interface InFlightCall {
  readonly callId: number;
  readonly tool: string;
  readonly controller: AbortController;
  readonly approvalRequestIds: Set<string>;
}

interface ToolCallResult {
  readonly tool: string;
  readonly ok: boolean;
  readonly structuredContent: Record<string, unknown> | null;
  readonly error: McpHostErrorEnvelope | null;
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/** `sha256:<64hex>` / `<64hex>` → `sha256:<lowerhex>`. 형식이 아니면 null. */
export function normalizeDigest(value: unknown): string | null {
  if (typeof value !== 'string') return null;
  const match = DIGEST_PATTERN.exec(value.trim());
  if (match === null) return null;
  return `sha256:${match[1]!.toLowerCase()}`;
}

function isOfficePath(path: string): boolean {
  const dot = path.lastIndexOf('.');
  if (dot <= 0) return false;
  return OFFICE_EXTENSIONS.has(path.slice(dot + 1).toLowerCase());
}

function cleanEnv(extra: Record<string, string>): Record<string, string> {
  const env: Record<string, string> = {};
  for (const [key, value] of Object.entries(process.env)) {
    if (typeof value === 'string') env[key] = value;
  }
  return { ...env, ...extra };
}

async function waitForExit(child: ChildProcess, timeoutMs: number): Promise<void> {
  if (child.exitCode !== null) return;
  await new Promise<void>((resolveExit) => {
    const timer = setTimeout(() => {
      try {
        child.kill('SIGKILL');
      } catch {
        /* already gone */
      }
      resolveExit();
    }, timeoutMs);
    child.once('exit', () => {
      clearTimeout(timer);
      resolveExit();
    });
  });
}

function parseToolResult(tool: string, raw: unknown): ToolCallResult {
  const record = isPlainObject(raw) ? raw : {};
  const structured = isPlainObject(record['structuredContent']) ? record['structuredContent'] : null;
  if (record['isError'] === true) {
    const content = Array.isArray(record['content']) ? record['content'] : [];
    const textBlock = content.find(
      (block): block is { type: string; text?: string } =>
        isPlainObject(block) && block['type'] === 'text' && typeof block['text'] === 'string',
    );
    let payload: Record<string, unknown> | null = null;
    if (textBlock?.text !== undefined) {
      try {
        const parsed: unknown = JSON.parse(textBlock.text);
        if (isPlainObject(parsed)) payload = parsed;
      } catch {
        payload = null;
      }
    }
    const code = typeof payload?.['code'] === 'string' ? payload['code'] : 'TOOL_HANDLER_ERROR';
    const message =
      typeof payload?.['message'] === 'string'
        ? payload['message']
        : textBlock?.text ?? `도구 ${tool}가 오류로 끝났습니다.`;
    return {
      tool,
      ok: false,
      structuredContent: null,
      error: {
        code,
        message,
        ...(typeof payload?.['recoverable'] === 'boolean' ? { recoverable: payload['recoverable'] } : {}),
        ...(typeof payload?.['documentUnchanged'] === 'boolean'
          ? { documentUnchanged: payload['documentUnchanged'] }
          : {}),
        ...(payload?.['details'] !== undefined ? { details: payload['details'] } : {}),
      },
    };
  }
  return { tool, ok: true, structuredContent: structured, error: null };
}

export class OfficeMcpHost {
  readonly #options: OfficeMcpHostOptions;
  readonly #transport: HostTransportKind;
  readonly #repoRoot: string;
  readonly #tsxCli: string;
  readonly #childScript: string;
  readonly #bundled: boolean;
  readonly #moduleDir: string | null;
  readonly #log: (message: string) => void;

  /** 셸이 "사용자가 연 파일"로 기록한 원장 — 경로 → 최신 지문(+지문 이력). */
  readonly #ledger = new Map<string, LedgerEntry>();
  /** 과거에 관찰한 지문 → 경로(열기 뒤 Workbench가 저장해 지문이 바뀌어도 등록을 잇는다). */
  readonly #digestIndex = new Map<string, string>();
  readonly #documents: AllowedDocument[] = [];
  #documentSequence = 0;

  #moduleState: HostModuleState = 'NOT_REGISTERED';
  #moduleRegisteredAt: string | null = null;
  #connection: {
    state: HostConnectionPhase;
    generation: number | null;
    lastError: McpHostErrorEnvelope | null;
  } = { state: 'disconnected', generation: null, lastError: null };
  #server: {
    state: 'stopped' | 'starting' | 'running' | 'error';
    pid: number | null;
    lastError?: McpHostErrorEnvelope | null;
  } = { state: 'stopped', pid: null };
  #session: McpClientSession | null = null;
  #connecting: AbortController | null = null;

  #controlServer: Server | null = null;
  #controlPath: string | null = null;
  #controlSocket: Socket | null = null;
  #readyWaiters: Array<(message: { url?: string; port?: number; tools?: number }) => void> = [];

  readonly #pendingApprovals = new Map<string, HostApprovalRequest>();
  readonly #inFlightCalls = new Map<number, InFlightCall>();
  #callSequence = 0;

  readonly #listeners = new Set<(event: HostEvent) => void>();
  #sdk: McpSdk | null = null;

  constructor(options: OfficeMcpHostOptions) {
    this.#options = options;
    this.#transport = options.transport ?? 'stdio';
    this.#bundled = options.bundled === true;
    this.#moduleDir = options.moduleDir === undefined ? null : resolve(options.moduleDir);
    this.#repoRoot =
      options.repoRoot ?? process.env['PKPILOT_REPO_ROOT'] ?? (this.#bundled ? dirname(here) : DEFAULT_REPO_ROOT);
    this.#tsxCli = join(this.#repoRoot, 'node_modules/tsx/dist/cli.mjs');
    // 독립 설치 번들은 esbuild 산출 `.mjs` 두 개로만 실행한다(소스 checkout·tsx 의존 없음).
    this.#childScript = join(here, this.#bundled ? 'office-mcp-server-child.mjs' : 'office-mcp-server-child.ts');
    this.#log = options.log ?? ((): void => undefined);
    this.#log(
      `host init bundled=${String(this.#bundled)} transport=${this.#transport} mcpilotDir=${this.#options.mcpilotDir}`,
    );
  }

  /** 자식 MCP 서버 프로세스 실행 인자·cwd — 번들은 node 로 직접, 소스는 tsx 로 실행한다. */
  #childInvocation(): { args: string[]; cwd: string } {
    if (this.#bundled) {
      return { args: [this.#childScript], cwd: this.#moduleDir ?? dirname(here) };
    }
    return { args: [this.#tsxCli, this.#childScript], cwd: this.#repoRoot };
  }

  get transport(): HostTransportKind {
    return this.#transport;
  }

  get mcpilotDir(): string {
    return this.#options.mcpilotDir;
  }

  onEvent(listener: (event: HostEvent) => void): () => void {
    this.#listeners.add(listener);
    return () => {
      this.#listeners.delete(listener);
    };
  }

  #emit(event: HostEvent): void {
    for (const listener of this.#listeners) {
      try {
        listener(event);
      } catch {
        /* listener 오류가 호스트를 멈추지 않는다 */
      }
    }
  }

  /* --------------------------------------------------------------------- */
  /* 상태 스냅샷                                                             */
  /* --------------------------------------------------------------------- */

  #files(): HostFileView[] {
    return this.#documents.map((doc) => ({
      fileId: doc.fileId,
      fileName: doc.fileName,
      byteLength: doc.byteLength,
      revision: doc.revision,
      originalDigest: doc.originalDigest,
      workspaceId: doc.workspaceId,
      path: doc.relativePath,
      mcpDocument: doc.mcpDocument === null ? null : { ...doc.mcpDocument },
    }));
  }

  #status(): HostStatus {
    return {
      host: {
        name: this.#options.hostName ?? HOST_NAME,
        version: this.#options.hostVersion ?? HOST_VERSION,
      },
      module: {
        moduleId: MODULE_ID,
        name: MODULE_NAME,
        version: MODULE_VERSION,
        state: this.#moduleState,
        toolCount: this.#moduleState === 'ACTIVE' ? (this.#session?.toolCount ?? 0) : 0,
        registeredAt: this.#moduleRegisteredAt,
      },
      connection: {
        serverId: SERVER_ID,
        state: this.#connection.state,
        generation: this.#connection.generation,
        lastError: this.#connection.lastError,
      },
      files: this.#files(),
      server: {
        state: this.#server.state,
        pid: this.#server.pid,
        transport: this.#transport,
        ...(this.#server.lastError === undefined ? {} : { lastError: this.#server.lastError }),
      },
    };
  }

  status(): HostStatus {
    return this.#status();
  }

  /** 테스트 전용 — 자식 HTTP 서버의 loopback URL·토큰(RPC로는 노출하지 않는다). */
  endpointInfo(): { url: string | null; token: string | null; transport: HostTransportKind } {
    return { url: this.#session?.url ?? null, token: this.#session?.token ?? null, transport: this.#transport };
  }

  /* --------------------------------------------------------------------- */
  /* 제어 소켓(자식 MCP 서버 ↔ 호스트: 승인·준비)                             */
  /* --------------------------------------------------------------------- */

  async #ensureControlServer(): Promise<string> {
    if (this.#controlServer !== null && this.#controlPath !== null) return this.#controlPath;
    const path =
      process.platform === 'win32'
        ? `\\\\.\\pipe\\pkpilot-mcp-${randomUUID().slice(0, 8)}`
        : join(tmpdir(), `pk-${randomUUID().slice(0, 8)}.sock`);
    const server = createServer((socket) => this.#onControlSocket(socket));
    await new Promise<void>((resolveListen, rejectListen) => {
      server.once('error', rejectListen);
      server.listen(path, () => resolveListen());
    });
    this.#controlServer = server;
    this.#controlPath = path;
    return path;
  }

  #onControlSocket(socket: Socket): void {
    this.#controlSocket = socket;
    let buffer = '';
    socket.on('data', (chunk: Buffer) => {
      buffer += chunk.toString('utf8');
      let index = buffer.indexOf('\n');
      while (index >= 0) {
        const line = buffer.slice(0, index).trim();
        buffer = buffer.slice(index + 1);
        if (line !== '') {
          try {
            this.#onControlMessage(JSON.parse(line) as Record<string, unknown>);
          } catch (error) {
            this.#log(`control message ignored: ${error instanceof Error ? error.message : String(error)}`);
          }
        }
        index = buffer.indexOf('\n');
      }
    });
    socket.on('close', () => {
      if (this.#controlSocket === socket) this.#controlSocket = null;
      // 자식이 사라지면 대기 중 승인은 전부 거부한다.
      for (const requestId of [...this.#pendingApprovals.keys()]) this.#resolveApproval(requestId, 'deny');
    });
    socket.on('error', () => undefined);
  }

  #onControlMessage(message: Record<string, unknown>): void {
    const type = message['type'];
    if (type === 'ready') {
      const waiters = this.#readyWaiters;
      this.#readyWaiters = [];
      for (const waiter of waiters) {
        waiter({
          ...(typeof message['url'] === 'string' ? { url: message['url'] } : {}),
          ...(typeof message['port'] === 'number' ? { port: message['port'] } : {}),
          ...(typeof message['tools'] === 'number' ? { tools: message['tools'] } : {}),
        });
      }
      return;
    }
    if (type === 'approval-request') {
      const requestId = String(message['requestId']);
      const request = isPlainObject(message['request']) ? message['request'] : {};
      const effect = String(request['effect'] ?? 'mutation');
      const permission = String(request['permission'] ?? 'ask');
      const entry: HostApprovalRequest = {
        requestId,
        tool: String(request['tool'] ?? ''),
        functionId: typeof request['functionId'] === 'string' ? request['functionId'] : null,
        effect: effect as HostApprovalRequest['effect'],
        permission: permission as HostApprovalRequest['permission'],
        documentId: typeof request['documentId'] === 'string' ? request['documentId'] : null,
        workspaceId: typeof request['workspaceId'] === 'string' ? request['workspaceId'] : null,
        path: typeof request['path'] === 'string' ? request['path'] : null,
        input: request['input'] ?? null,
        requestedAt: new Date().toISOString(),
      };
      if (this.#inFlightCalls.size === 1) {
        const call = [...this.#inFlightCalls.values()][0];
        call?.approvalRequestIds.add(requestId);
      }
      this.#pendingApprovals.set(requestId, entry);
      this.#emit({ type: 'approval-request', request: entry });
      return;
    }
    if (type === 'log' && typeof message['message'] === 'string') {
      this.#log(`[child] ${message['message']}`);
    }
  }

  #writeControl(message: Record<string, unknown>): boolean {
    const socket = this.#controlSocket;
    if (socket === null || socket.destroyed) return false;
    try {
      socket.write(`${JSON.stringify(message)}\n`);
      return true;
    } catch {
      return false;
    }
  }

  #resolveApproval(requestId: string, decision: 'allow' | 'deny'): void {
    if (!this.#pendingApprovals.has(requestId)) return;
    this.#pendingApprovals.delete(requestId);
    this.#writeControl({ type: 'approval-response', requestId, decision });
    this.#emit({ type: 'approval-resolved', requestId, decision });
  }

  #waitReady(timeoutMs: number): Promise<{ url?: string; port?: number; tools?: number }> {
    return new Promise((resolveReady, rejectReady) => {
      const timer = setTimeout(() => {
        rejectReady(
          new HostError('HOST_TIMEOUT', `MCP 서버 프로세스가 ${String(timeoutMs)}ms 안에 준비되지 않았습니다.`),
        );
      }, timeoutMs);
      this.#readyWaiters.push((message) => {
        clearTimeout(timer);
        resolveReady(message);
      });
    });
  }

  /* --------------------------------------------------------------------- */
  /* MCP SDK 클라이언트(자식 프로세스 transport)                              */
  /* --------------------------------------------------------------------- */

  async #loadSdk(): Promise<McpSdk> {
    if (this.#sdk !== null) return this.#sdk;
    const sdkRoot = join(this.#options.mcpilotDir, 'node_modules/@modelcontextprotocol/sdk');
    const clientBase = join(sdkRoot, 'dist/esm/client');
    const [{ Client }, { StdioClientTransport }, { StreamableHTTPClientTransport }] = (await Promise.all([
      import(pathToFileURL(join(clientBase, 'index.js')).href),
      import(pathToFileURL(join(clientBase, 'stdio.js')).href),
      import(pathToFileURL(join(clientBase, 'streamableHttp.js')).href),
    ])) as [
      { Client: new (info: { name: string; version: string }) => McpSdkClient },
      { StdioClientTransport: new (params: unknown) => unknown },
      { StreamableHTTPClientTransport: new (url: URL, options?: unknown) => unknown },
    ];
    this.#sdk = {
      Client,
      StdioClientTransport,
      StreamableHTTPClientTransport,
    };
    return this.#sdk;
  }

  #workspaces(): Array<{ id: string; root: string }> {
    return this.#documents.map((doc) => ({ id: doc.workspaceId, root: doc.root }));
  }

  async #startStdioSession(signal?: AbortSignal): Promise<McpClientSession> {
    const sdk = await this.#loadSdk();
    const controlPath = await this.#ensureControlServer();
    const config = {
      mcpilotDir: this.#options.mcpilotDir,
      transport: 'stdio',
      workspaces: this.#workspaces(),
    };
    const invocation = this.#childInvocation();
    const transport = new sdk.StdioClientTransport({
      command: process.execPath,
      args: invocation.args,
      cwd: invocation.cwd,
      env: cleanEnv({
        PKPILOT_MCP_APPROVAL_ENDPOINT: controlPath,
        PKPILOT_MCP_SERVER_CONFIG: JSON.stringify(config),
      }),
      stderr: 'pipe',
    }) as {
      pid?: number | null;
      stderr?: { on?(event: string, listener: (chunk: Buffer) => void): void } | null;
      close?: () => Promise<void> | void;
    };
    transport.stderr?.on?.('data', (chunk: Buffer) => {
      this.#log(`[mcp-server] ${chunk.toString('utf8').trimEnd()}`);
    });
    const client = new sdk.Client({ name: 'pkpilot-office-host', version: this.#options.hostVersion ?? HOST_VERSION });
    const connectPromise = (async () => {
      await client.connect(transport);
      const listed = await client.listTools();
      return listed;
    })();
    const listed = await this.#raceAbort(connectPromise, signal, async () => {
      try {
        await client.close();
      } catch {
        /* ignore */
      }
    });
    this.#log(`stdio MCP session ready pid=${String(transport.pid ?? '-')} tools=${String(listed.tools?.length ?? 0)}`);
    return {
      client,
      transport,
      pid: typeof transport.pid === 'number' ? transport.pid : null,
      toolCount: listed.tools?.length ?? 0,
    };
  }

  async #startHttpSession(signal?: AbortSignal): Promise<McpClientSession> {
    const sdk = await this.#loadSdk();
    const controlPath = await this.#ensureControlServer();
    const token = randomBytes(24).toString('hex'); // 48 chars — frozen HTTP 서버 최소 32자
    const config = {
      mcpilotDir: this.#options.mcpilotDir,
      transport: 'http',
      token,
      port: 0,
      workspaces: this.#workspaces(),
    };
    const readyPromise = this.#waitReady(READY_TIMEOUT_MS);
    const invocation = this.#childInvocation();
    const child = spawn(process.execPath, invocation.args, {
      cwd: invocation.cwd,
      env: cleanEnv({
        PKPILOT_MCP_APPROVAL_ENDPOINT: controlPath,
        PKPILOT_MCP_SERVER_CONFIG: JSON.stringify(config),
      }),
      stdio: ['ignore', 'ignore', 'pipe'],
    });
    child.stderr?.on('data', (chunk: Buffer) => {
      this.#log(`[mcp-server] ${chunk.toString('utf8').trimEnd()}`);
    });
    const ready = await this.#raceAbort(readyPromise, signal, () => {
      child.kill('SIGTERM');
    });
    if (typeof ready.url !== 'string') {
      child.kill('SIGTERM');
      throw new HostError('HOST_ERROR', 'MCP HTTP 서버가 loopback URL을 알리지 않았습니다.');
    }
    const mcpUrl = `${ready.url.replace(/\/$/, '')}/mcp`;
    const transport = new sdk.StreamableHTTPClientTransport(new URL(mcpUrl), {
      requestInit: { headers: { Authorization: `Bearer ${token}` } },
    }) as { close?: () => Promise<void> | void };
    const client = new sdk.Client({ name: 'pkpilot-office-host', version: this.#options.hostVersion ?? HOST_VERSION });
    try {
      const listed = await this.#raceAbort(
        (async () => {
          await client.connect(transport);
          return await client.listTools();
        })(),
        signal,
        async () => {
          try {
            await client.close();
          } catch {
            /* ignore */
          }
          child.kill('SIGTERM');
        },
      );
      this.#log(`http MCP session ready pid=${String(child.pid ?? '-')} tools=${String(listed.tools?.length ?? 0)}`);
      return {
        client,
        transport,
        pid: child.pid ?? null,
        toolCount: listed.tools?.length ?? 0,
        child,
        url: mcpUrl,
        token,
      };
    } catch (error) {
      child.kill('SIGTERM');
      throw error;
    }
  }

  async #raceAbort<T>(promise: Promise<T>, signal: AbortSignal | undefined, onAbort: () => void | Promise<void>): Promise<T> {
    if (signal === undefined) return await promise;
    if (signal.aborted) {
      await onAbort();
      throw new HostError('CONNECT_CANCELLED', '연결이 취소되었습니다.');
    }
    return await new Promise<T>((resolvePromise, rejectPromise) => {
      const onAbortListener = (): void => {
        void Promise.resolve(onAbort()).finally(() => {
          rejectPromise(new HostError('CONNECT_CANCELLED', '연결이 취소되었습니다.'));
        });
      };
      signal.addEventListener('abort', onAbortListener, { once: true });
      promise.then(
        (value) => {
          signal.removeEventListener('abort', onAbortListener);
          resolvePromise(value);
        },
        (error: unknown) => {
          signal.removeEventListener('abort', onAbortListener);
          rejectPromise(error instanceof Error ? error : new Error(String(error)));
        },
      );
    });
  }

  async #ensureSession(signal?: AbortSignal): Promise<McpClientSession> {
    if (this.#session !== null) return this.#session;
    this.#server = { state: 'starting', pid: null };
    try {
      const session = this.#transport === 'http' ? await this.#startHttpSession(signal) : await this.#startStdioSession(signal);
      this.#session = session;
      this.#server = { state: 'running', pid: session.pid };
      return session;
    } catch (error) {
      const envelope =
        error instanceof HostError
          ? error.toEnvelope()
          : { code: 'HOST_ERROR', message: error instanceof Error ? error.message : String(error) };
      this.#server = { state: 'error', pid: null, lastError: envelope };
      throw error;
    }
  }

  async #closeSession(): Promise<void> {
    const session = this.#session;
    this.#session = null;
    if (session === null) {
      this.#server = { state: 'stopped', pid: null };
      return;
    }
    this.#controlSocket?.destroy();
    this.#controlSocket = null;
    try {
      await session.client.close();
    } catch {
      /* already closed */
    }
    try {
      await session.transport.close?.();
    } catch {
      /* ignore */
    }
    if (session.child !== undefined) await waitForExit(session.child, CLOSE_GRACE_MS);
    this.#server = { state: 'stopped', pid: null };
  }

  /* --------------------------------------------------------------------- */
  /* 사용자 선택 파일 원장 · 허용 파일                                        */
  /* --------------------------------------------------------------------- */

  noteOpenedFile(params: unknown): { ok: true } {
    const record = isPlainObject(params) ? params : {};
    const rawPath = record['path'];
    if (typeof rawPath !== 'string' || rawPath.length === 0 || rawPath.includes('\0') || !isAbsolute(rawPath)) {
      throw new HostError('INVALID_REQUEST', 'noteOpenedFile: path must be an absolute path.');
    }
    const digest = normalizeDigest(record['sha256'] ?? record['digest']);
    if (digest === null) {
      throw new HostError('INVALID_REQUEST', 'noteOpenedFile: sha256 must be a 64-hex digest.');
    }
    const path = resolve(rawPath);
    if (!isOfficePath(path)) {
      throw new HostError('INVALID_REQUEST', `noteOpenedFile: not an Office document: ${basename(path)}`);
    }
    const byteLength = typeof record['byteLength'] === 'number' ? record['byteLength'] : 0;
    const fileName =
      typeof record['fileName'] === 'string' && record['fileName'] !== '' ? record['fileName'] : basename(path);
    const existing = this.#ledger.get(path);
    if (existing === undefined) {
      this.#ledger.set(path, { path, fileName, byteLength, digest, seen: new Set([digest]) });
    } else {
      existing.fileName = fileName;
      existing.byteLength = byteLength;
      existing.digest = digest;
      existing.seen.add(digest);
    }
    for (const seenDigest of this.#ledger.get(path)!.seen) this.#digestIndex.set(seenDigest, path);
    this.#log(`ledger + ${basename(path)} (${digest.slice(0, 19)}…)`);
    return { ok: true };
  }

  async addDocument(params: unknown): Promise<HostStatus> {
    const record = isPlainObject(params) ? params : {};
    const fileName = typeof record['fileName'] === 'string' ? record['fileName'].trim() : '';
    if (fileName === '') {
      throw new HostError('INVALID_REQUEST', 'addDocument: fileName 이 필요합니다.');
    }
    const digest = normalizeDigest(record['originalDigest']);
    if (digest === null) {
      throw new HostError(
        'DOCUMENT_NOT_ALLOWED',
        '문서 지문(originalDigest)이 없어 허용 파일로 등록할 수 없습니다 — Workbench에서 연 문서만 허용합니다.',
        { recoverable: true, documentUnchanged: true },
      );
    }
    const ledgerPath = this.#digestIndex.get(digest);
    const ledgerEntry = ledgerPath === undefined ? undefined : this.#ledger.get(ledgerPath);
    if (ledgerEntry === undefined) {
      throw new HostError(
        'DOCUMENT_NOT_ALLOWED',
        '사용자가 대화상자·드롭으로 연 파일 기록과 일치하지 않습니다 — 셸이 기록한 파일만 MCP 허용 목록에 넣을 수 있습니다.',
        { recoverable: true, documentUnchanged: true, details: { digest } },
      );
    }
    const existing = this.#documents.find((doc) => doc.path === ledgerEntry.path);
    if (existing !== undefined) return this.#status();

    let bytes: Uint8Array;
    try {
      bytes = new Uint8Array(await readFile(ledgerEntry.path));
    } catch (error) {
      throw new HostError('FILE_NOT_FOUND', `허용 파일을 읽지 못했습니다: ${ledgerEntry.fileName}`, {
        recoverable: true,
        documentUnchanged: true,
        details: { reason: (error as NodeJS.ErrnoException).code ?? 'read-failed' },
      });
    }
    const actual = `sha256:${sha256Hex(bytes)}`;
    if (actual !== ledgerEntry.digest) {
      throw new HostError(
        'EXTERNAL_MODIFICATION',
        `파일이 열린 뒤 셸이 기록하지 않은 변경이 있습니다 — 허용 목록에 넣지 않았습니다(${ledgerEntry.fileName}).`,
        {
          recoverable: true,
          documentUnchanged: true,
          details: { expectedDigest: ledgerEntry.digest, actualDigest: actual },
        },
      );
    }

    this.#documentSequence += 1;
    const sequence = this.#documentSequence;
    const doc: AllowedDocument = {
      fileId: `file:${sequence}`,
      workspaceId: `doc${sequence}`,
      path: ledgerEntry.path,
      root: dirname(ledgerEntry.path),
      relativePath: basename(ledgerEntry.path),
      fileName,
      byteLength: bytes.length,
      revision: typeof record['revision'] === 'string' ? record['revision'] : null,
      originalDigest: digest,
      mcpDocument: null,
    };
    this.#documents.push(doc);
    this.#log(`allowed document + ${doc.fileId} ${doc.workspaceId}:${doc.relativePath}`);
    await this.#restartForWorkspaceChange();
    return this.#status();
  }

  async removeDocument(params: unknown): Promise<HostStatus> {
    const record = isPlainObject(params) ? params : {};
    const fileId = typeof record['fileId'] === 'string' ? record['fileId'] : '';
    const index = this.#documents.findIndex((doc) => doc.fileId === fileId);
    if (index < 0) {
      throw new HostError('DOCUMENT_NOT_FOUND', `허용 파일 ${fileId}이(가) 없습니다.`, {
        recoverable: true,
        documentUnchanged: true,
      });
    }
    this.#documents.splice(index, 1);
    this.#log(`allowed document - ${fileId}`);
    await this.#restartForWorkspaceChange();
    return this.#status();
  }

  /**
   * 허용 파일 목록이 바뀌면 모듈의 `workspaces` 가 바뀌므로 서버 child process 를 재기동한다.
   * (A 모듈은 생성 시 workspace 목록을 고정한다.) 세션 문서 id는 새 프로세스에서 무효이므로
   * 연결은 끊긴 상태로 두고 mcpDocument 추적을 초기화한다.
   */
  async #restartForWorkspaceChange(): Promise<void> {
    const wasConnected =
      this.#connection.state === 'connected' ||
      this.#connection.state === 'connecting' ||
      this.#connection.state === 'reconnecting';
    if (this.#session !== null) await this.#closeSession();
    for (const doc of this.#documents) doc.mcpDocument = null;
    if (wasConnected) {
      this.#connection = { state: 'disconnected', generation: null, lastError: null };
    }
    if (this.#moduleState === 'ACTIVE') {
      try {
        await this.#ensureSession();
      } catch (error) {
        this.#moduleState = 'FAILED';
        throw error;
      }
    }
  }

  /* --------------------------------------------------------------------- */
  /* 모듈 등록/해제 · 기동/정지 · 연결/해제                                  */
  /* --------------------------------------------------------------------- */

  async registerModule(): Promise<HostStatus> {
    if (this.#moduleState === 'ACTIVE' && this.#session !== null) return this.#status();
    try {
      await this.#ensureSession();
    } catch (error) {
      this.#moduleState = 'FAILED';
      throw error;
    }
    this.#moduleState = 'ACTIVE';
    this.#moduleRegisteredAt = new Date().toISOString();
    this.#log(`module registered tools=${String(this.#session?.toolCount ?? 0)}`);
    return this.#status();
  }

  async unregisterModule(): Promise<HostStatus> {
    await this.#closeSession();
    this.#moduleState = 'NOT_REGISTERED';
    this.#moduleRegisteredAt = null;
    this.#connection = { state: 'disconnected', generation: null, lastError: null };
    return this.#status();
  }

  async start(): Promise<HostStatus> {
    if (this.#moduleState === 'NOT_REGISTERED') {
      throw new HostError('MODULE_NOT_REGISTERED', 'Office 모듈이 등록되어 있지 않습니다 — 먼저 모듈 등록을 하세요.');
    }
    if (this.#session !== null) {
      this.#moduleState = 'ACTIVE';
      return this.#status();
    }
    try {
      await this.#ensureSession();
    } catch (error) {
      this.#moduleState = 'FAILED';
      throw error;
    }
    this.#moduleState = 'ACTIVE';
    return this.#status();
  }

  async stop(): Promise<HostStatus> {
    if (this.#moduleState === 'NOT_REGISTERED') {
      throw new HostError('MODULE_NOT_REGISTERED', 'Office 모듈이 등록되어 있지 않습니다.');
    }
    await this.#closeSession();
    this.#moduleState = 'DETACHED';
    this.#connection = { state: 'disconnected', generation: null, lastError: null };
    for (const doc of this.#documents) doc.mcpDocument = null;
    return this.#status();
  }

  async connect(): Promise<HostStatus> {
    if (this.#moduleState === 'NOT_REGISTERED') {
      throw new HostError('MODULE_NOT_REGISTERED', 'Office 모듈이 등록되어 있지 않습니다 — 먼저 모듈 등록을 하세요.');
    }
    if (this.#connecting !== null) {
      throw new HostError('ALREADY_CONNECTING', '이미 연결 중입니다.');
    }
    const controller = new AbortController();
    this.#connecting = controller;
    this.#connection = { state: 'connecting', generation: null, lastError: null };
    try {
      await this.#ensureSession(controller.signal);
      if (controller.signal.aborted) {
        await this.#closeSession();
        this.#connection = { state: 'cancelled', generation: null, lastError: null };
        return this.#status();
      }
      const generation = (this.#connection.generation ?? 0) + 1;
      this.#connection = { state: 'connected', generation, lastError: null };
      return this.#status();
    } catch (error) {
      if (controller.signal.aborted || (error instanceof HostError && error.code === 'CONNECT_CANCELLED')) {
        await this.#closeSession();
        this.#connection = { state: 'cancelled', generation: null, lastError: null };
        return this.#status();
      }
      const envelope =
        error instanceof HostError
          ? error.toEnvelope()
          : { code: 'HOST_ERROR', message: error instanceof Error ? error.message : String(error) };
      this.#connection = { state: 'error', generation: null, lastError: envelope };
      throw error;
    } finally {
      this.#connecting = null;
    }
  }

  async disconnect(): Promise<HostStatus> {
    await this.#closeSession();
    this.#connection = { state: 'disconnected', generation: null, lastError: null };
    if (this.#moduleState === 'ACTIVE') this.#moduleState = 'DETACHED';
    for (const doc of this.#documents) doc.mcpDocument = null;
    return this.#status();
  }

  async reconnect(): Promise<HostStatus> {
    if (this.#moduleState === 'NOT_REGISTERED') {
      throw new HostError('MODULE_NOT_REGISTERED', 'Office 모듈이 등록되어 있지 않습니다 — 먼저 모듈 등록을 하세요.');
    }
    await this.#closeSession();
    for (const doc of this.#documents) doc.mcpDocument = null;
    this.#connection = { state: 'reconnecting', generation: this.#connection.generation, lastError: null };
    const controller = new AbortController();
    this.#connecting = controller;
    try {
      await this.#ensureSession(controller.signal);
      if (controller.signal.aborted) {
        await this.#closeSession();
        this.#connection = { state: 'cancelled', generation: null, lastError: null };
        return this.#status();
      }
      this.#connection = { state: 'connected', generation: (this.#connection.generation ?? 0) + 1, lastError: null };
      return this.#status();
    } catch (error) {
      if (controller.signal.aborted || (error instanceof HostError && error.code === 'CONNECT_CANCELLED')) {
        await this.#closeSession();
        this.#connection = { state: 'cancelled', generation: null, lastError: null };
        return this.#status();
      }
      const envelope =
        error instanceof HostError
          ? error.toEnvelope()
          : { code: 'HOST_ERROR', message: error instanceof Error ? error.message : String(error) };
      this.#connection = { state: 'error', generation: this.#connection.generation, lastError: envelope };
      throw error;
    } finally {
      this.#connecting = null;
    }
  }

  async cancel(): Promise<HostStatus> {
    if (this.#connecting !== null) {
      this.#connecting.abort();
      this.#connection = { state: 'cancelled', generation: null, lastError: null };
    }
    for (const call of [...this.#inFlightCalls.values()]) {
      for (const requestId of call.approvalRequestIds) this.#resolveApproval(requestId, 'deny');
      call.controller.abort();
    }
    return this.#status();
  }

  respondApproval(params: unknown): { ok: true } {
    const record = isPlainObject(params) ? params : {};
    const requestId = typeof record['requestId'] === 'string' ? record['requestId'] : '';
    const decision = record['decision'];
    if (decision !== 'allow' && decision !== 'deny') {
      throw new HostError('INVALID_REQUEST', 'respondApproval: decision must be allow or deny.');
    }
    if (!this.#pendingApprovals.has(requestId)) {
      throw new HostError('APPROVAL_NOT_FOUND', `대기 중인 승인 요청 ${requestId}이(가) 없습니다.`);
    }
    this.#resolveApproval(requestId, decision);
    return { ok: true };
  }

  /* --------------------------------------------------------------------- */
  /* 도구 호출 (허용 목록 게이트 · 승인 대기 · 취소 · 문서 상태 추적)           */
  /* --------------------------------------------------------------------- */

  #enforceAllowlist(name: string, args: Record<string, unknown>): McpHostErrorEnvelope | null {
    if (name !== 'office_document_open' && name !== 'office_document_create') return null;
    const workspaceId = typeof args['workspaceId'] === 'string' ? args['workspaceId'] : null;
    const path = typeof args['path'] === 'string' ? args['path'] : null;
    const allowed = this.#documents.find((doc) => doc.workspaceId === workspaceId && doc.relativePath === path);
    if (allowed !== undefined) return null;
    return {
      code: 'PATH_OUTSIDE_WORKSPACE',
      message: `허용 목록에 없는 경로입니다 — workspace=${workspaceId ?? '(missing)'} path=${path ?? '(missing)'}. 허용 파일 등록(addDocument)된 문서만 MCP가 열 수 있습니다.`,
      recoverable: true,
      documentUnchanged: true,
      details: { reason: 'not-in-host-allowlist', workspaceId, path },
    };
  }

  #trackDocumentState(name: string, structured: Record<string, unknown> | null): void {
    if (structured === null) return;
    if (name === 'office_document_open' || name === 'office_document_create') {
      const document = structured['document'];
      if (!isPlainObject(document)) return;
      const documentId = typeof document['documentId'] === 'string' ? document['documentId'] : null;
      const revision = typeof document['revision'] === 'string' ? document['revision'] : null;
      if (documentId === null || revision === null) return;
      const fileRef = typeof document['fileRef'] === 'string' ? document['fileRef'] : null;
      const entry =
        this.#documents.find((doc) => `office://${doc.workspaceId}/${doc.relativePath}` === fileRef) ??
        this.#documents.find(
          (doc) => doc.workspaceId === document['workspaceId'] && doc.relativePath === document['path'],
        );
      if (entry !== undefined) entry.mcpDocument = { documentId, revision, dirty: false };
      return;
    }
    if (name === 'office_document_save') {
      const saved = structured['saved'];
      if (!isPlainObject(saved)) return;
      const documentId = typeof saved['documentId'] === 'string' ? saved['documentId'] : null;
      const revision = typeof saved['revision'] === 'string' ? saved['revision'] : null;
      if (documentId === null || revision === null) return;
      const entry = this.#documents.find((doc) => doc.mcpDocument?.documentId === documentId);
      if (entry !== undefined) entry.mcpDocument = { documentId, revision, dirty: false };
      return;
    }
    if (name === 'office_document_close') {
      const documentId = typeof structured['documentId'] === 'string' ? structured['documentId'] : null;
      const entry = this.#documents.find((doc) => doc.mcpDocument?.documentId === documentId);
      if (entry !== undefined) entry.mcpDocument = null;
      return;
    }
    const documentId = typeof structured['documentId'] === 'string' ? structured['documentId'] : null;
    const meta = isPlainObject(structured['meta']) ? structured['meta'] : null;
    const revisionAfter = typeof meta?.['revisionAfter'] === 'string' ? meta['revisionAfter'] : null;
    if (documentId !== null && revisionAfter !== null) {
      const entry = this.#documents.find((doc) => doc.mcpDocument?.documentId === documentId);
      if (entry !== undefined && entry.mcpDocument !== null) {
        entry.mcpDocument = { documentId, revision: revisionAfter, dirty: true };
      }
    }
  }

  async callTool(params: unknown): Promise<ToolCallResult> {
    const record = isPlainObject(params) ? params : {};
    const name = typeof record['name'] === 'string' ? record['name'] : '';
    if (name === '') throw new HostError('INVALID_REQUEST', 'callTool: name 이 필요합니다.');
    const args = record['args'];
    if (args !== undefined && args !== null && !isPlainObject(args)) {
      throw new HostError('INVALID_REQUEST', 'callTool: args 는 JSON object 여야 합니다.');
    }
    const argsObject = isPlainObject(args) ? args : {};
    if (this.#connection.state !== 'connected' || this.#session === null) {
      throw new HostError('NOT_CONNECTED', 'MCP 세션이 연결되어 있지 않습니다 — 먼저 연결하세요.');
    }
    const blocked = this.#enforceAllowlist(name, argsObject);
    if (blocked !== null) return { tool: name, ok: false, structuredContent: null, error: blocked };

    const session = this.#session;
    const callId = ++this.#callSequence;
    const controller = new AbortController();
    const call: InFlightCall = { callId, tool: name, controller, approvalRequestIds: new Set() };
    this.#inFlightCalls.set(callId, call);
    try {
      const raw = await session.client.callTool({ name, arguments: argsObject }, undefined, {
        signal: controller.signal,
      });
      const result = parseToolResult(name, raw);
      if (result.ok) this.#trackDocumentState(name, result.structuredContent);
      return result;
    } catch (error) {
      if (controller.signal.aborted) {
        return {
          tool: name,
          ok: false,
          structuredContent: null,
          error: {
            code: 'TOOL_CANCELLED',
            message: '진행 중 도구 호출이 취소되었습니다 — 문서는 변경되지 않았습니다.',
            recoverable: true,
            documentUnchanged: true,
          },
        };
      }
      return {
        tool: name,
        ok: false,
        structuredContent: null,
        error: {
          code: 'HOST_ERROR',
          message: error instanceof Error ? error.message : String(error),
          recoverable: true,
          documentUnchanged: true,
        },
      };
    } finally {
      for (const requestId of call.approvalRequestIds) this.#resolveApproval(requestId, 'deny');
      this.#inFlightCalls.delete(callId);
    }
  }

  /* --------------------------------------------------------------------- */
  /* RPC 디스패치 · 종료                                                     */
  /* --------------------------------------------------------------------- */

  async handle(method: string, params: unknown): Promise<unknown> {
    switch (method) {
      case 'status':
        return this.#status();
      case 'noteOpenedFile':
        return this.noteOpenedFile(params);
      case 'registerModule':
        return await this.registerModule();
      case 'unregisterModule':
        return await this.unregisterModule();
      case 'start':
        return await this.start();
      case 'stop':
        return await this.stop();
      case 'connect':
        return await this.connect();
      case 'disconnect':
        return await this.disconnect();
      case 'reconnect':
        return await this.reconnect();
      case 'cancel':
        return await this.cancel();
      case 'addDocument':
        return await this.addDocument(params);
      case 'removeDocument':
        return await this.removeDocument(params);
      case 'callTool':
        return await this.callTool(params);
      case 'respondApproval':
        return this.respondApproval(params);
      case 'shutdown':
        await this.shutdown();
        return { ok: true };
      default:
        throw new HostError('UNKNOWN_METHOD', `알 수 없는 호스트 메서드: ${method}`);
    }
  }

  async shutdown(): Promise<void> {
    this.#connecting?.abort();
    for (const requestId of [...this.#pendingApprovals.keys()]) this.#resolveApproval(requestId, 'deny');
    await this.#closeSession();
    if (this.#controlServer !== null) {
      const server = this.#controlServer;
      this.#controlServer = null;
      await new Promise<void>((resolveClose) => server.close(() => resolveClose()));
    }
    if (this.#controlPath !== null && process.platform !== 'win32') {
      await unlink(this.#controlPath).catch(() => undefined);
    }
    this.#controlPath = null;
  }
}

export type { ToolCallResult };
